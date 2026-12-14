import ExcelJS from "exceljs";
import { ACCOUNT_MAP, BOGOTA_CARD_DATE_TOLERANCE_DAYS, FILL_AMBIGUOUS, FILL_MATCHED, FILL_NO_MATCH, VALUE_TOLERANCE } from "./config";
import { setComment, setFill } from "./excel-helpers";
import {
  applyCountMatching,
  applyGroupTotalMatch,
  applyReverseCombo,
  bestByNit,
  bestByTercero,
  identityDocFor,
  findCandidates,
  pairBatch,
  sharedNameTokens,
  tryMultiMatch,
  tryMultiMatchNoCode,
} from "./matching";
import { fixCompensacionDates, findHeaderRowAndCols, READERS, REQUIRED_HEADERS_HINT } from "./readers";
import { loadSapDocs } from "./sap";
import type { AccountStats, BankMove, CellWrite, SapDoc, SummaryRow } from "./types";
import { FIDUCIA_TERCEROS, fiduciaCodeForBankText, isBankFee, isCashDepositText, isFiduciaDoc, isFiduciaText, norm, normAccount, sameMonth } from "./utils";

export interface ReconcileInput {
  sapBuffer: Buffer;
  /** Buffer de cada archivo de banco descargado, indexado por la llave (cuenta SAP) de ACCOUNT_MAP. */
  bankBuffers: Map<string, Buffer>;
}

export interface AccountResult {
  cuentaKey: string;
  archivo: string;
  outputFileName: string;
  workbookBuffer: Buffer;
  /** Cada celda que se escribio en esta corrida, para poder aplicarlas con
   * un PATCH quirurgico en vez de subir el archivo completo (ver CellWrite
   * en types.ts). */
  writes: CellWrite[];
  stats: AccountStats;
}

export interface ReconcileOutput {
  results: AccountResult[];
  summaryRows: SummaryRow[];
  unusedDocs: SapDoc[];
  resumenBuffer: Buffer;
  totalSapDocs: number;
}

function isEmptyDoc(v: unknown): boolean {
  return v === null || v === undefined || v === "";
}

// Una celda con documento ya puede traer un solo # o una combinación
// ("81073, 81074", "81216-81217"); se extraen todos los números que
// contenga para poder marcar esos documentos como usados.
function extractDocNums(v: unknown): string[] {
  if (isEmptyDoc(v)) return [];
  return String(v).match(/\d+/g) ?? [];
}

export async function reconcile({ sapBuffer, bankBuffers }: ReconcileInput): Promise<ReconcileOutput> {
  const pool = await loadSapDocs(sapBuffer);
  return reconcileDocs(pool, bankBuffers);
}

export async function reconcileDocs(pool: SapDoc[], bankBuffers: Map<string, Buffer>, cancelledPool: SapDoc[] = []): Promise<ReconcileOutput> {
  if (pool.length === 0) {
    throw new Error("No hay documentos SAP para conciliar (revisa fechas/valores).");
  }

  const results: AccountResult[] = [];
  const summaryRows: SummaryRow[] = [];

  const poolByDocNum = new Map<string, SapDoc[]>();
  // Indice por valor redondeado, para calcular rapido (sin recorrer todo el
  // pool por cada movimiento) que tan cerca esta el mejor documento
  // candidato de cada movimiento bancario.
  const poolByValue = new Map<number, SapDoc[]>();
  for (const d of pool) {
    if (!poolByDocNum.has(d.docNum)) poolByDocNum.set(d.docNum, []);
    poolByDocNum.get(d.docNum)!.push(d);
    const k = Math.round(d.value);
    if (!poolByValue.has(k)) poolByValue.set(k, []);
    poolByValue.get(k)!.push(d);
  }

  for (const [accountKey, { file: fname, format: fmt }] of Object.entries(ACCOUNT_MAP)) {
    const buffer = bankBuffers.get(accountKey);
    if (!buffer) continue; // no se encontró/descargó el archivo, se omite

    const wb = new ExcelJS.Workbook();
    // exceljs augmenta el tipo global `Buffer` de forma incompatible con la
    // versión actual de @types/node; el cast evita ese choque de tipos.
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    await wb.xlsx.load(buffer as any);

    // Fechas con dia y mes invertidos al cargar el extracto.
    fixCompensacionDates(wb, fmt !== "compensacion");

    const reader = READERS[fmt];
    const hint = REQUIRED_HEADERS_HINT[fmt];

    const stats: AccountStats = {
      cuentaKey: accountKey,
      archivo: fname,
      matchExacto: 0,
      matchTolerancia: 0,
      matchValorUnico: 0,
      matchPar: 0,
      matchConteo: 0,
      matchInverso: 0,
      matchGrupo: 0,
      ambiguos: 0,
      sinDocumento: 0,
      comisionesIgnoradas: 0,
      yaTeniaDocumento: 0,
      fueraDeRango: 0,
    };
    const writes: CellWrite[] = [];

    // Pre-pasada: leer TODAS las hojas y reservar, antes de cruzar nada, los
    // documentos que ya estan escritos en alguna fila de este archivo. Si la
    // reserva se hiciera fila por fila durante el cruce, una fila vacia que
    // se procesa ANTES de otra fila ya conciliada (mismo valor, dias
    // distintos) tomaria el documento todavia "libre" y quedaria relacionado
    // dos veces. La reserva se limita a las patas del documento que
    // pertenecen a ESTA cuenta: un documento entre dos cuentas propias (ej.
    // venta de dolares Miami -> Bancolombia) tiene una pata por archivo, y
    // reservar la del otro banco lo dejaria sin conciliar alla.
    const sheetsData: { ws: ExcelJS.Worksheet; moves: BankMove[] }[] = [];
    for (const ws of wb.worksheets) {
      const found = findHeaderRowAndCols(ws, hint);
      if (!found) continue;
      const moves = reader(ws, found.headers, found.headerRow);
      sheetsData.push({ ws, moves });

      for (const mv of moves) {
        if (isEmptyDoc(mv.docValue)) continue;
        const allowed = new Set(
          [mv.cuentaOverride ?? normAccount(accountKey)].flat()
        );
        for (const num of extractDocNums(mv.docValue)) {
          const legs = poolByDocNum.get(num);
          if (!legs) continue;
          const legsHere = legs.filter((d) => allowed.has(d.cuenta));
          for (const d of legsHere.length > 0 ? legsHere : legs) {
            if (!d.used) {
              d.used = true;
              d.usedBy = `${fname}!${ws.name}!R${mv.row}`;
            }
          }
        }
      }
    }

    // Recibos/pagos CANCELADOS que quedaron escritos en el banco: si SAP tiene
    // un documento nuevo del mismo tercero, valor y cuenta (el que lo
    // sustituyo, con numero mayor) que no esta usado en ninguna fila, se
    // reemplaza el numero cancelado por el nuevo. Es la unica situacion en la
    // que se cambia un documento ya descargado (81399->81993, 82519->82629).
    if (cancelledPool.length > 0) {
      const cancelledByNum = new Map<string, SapDoc[]>();
      for (const c of cancelledPool) {
        if (!cancelledByNum.has(c.docNum)) cancelledByNum.set(c.docNum, []);
        cancelledByNum.get(c.docNum)!.push(c);
      }
      for (const { ws, moves } of sheetsData) {
        for (const mv of moves) {
          if (isEmptyDoc(mv.docValue)) continue;
          const nums = extractDocNums(mv.docValue);
          if (nums.length !== 1) continue;
          const canc = cancelledByNum.get(nums[0]);
          if (!canc) continue;
          const allowed = new Set([mv.cuentaOverride ?? normAccount(accountKey)].flat());
          const leg = canc.find((c) => allowed.has(c.cuenta));
          if (!leg) continue;
          // Mismo tipo/cuenta/valor y numero mayor. Se prefiere el MISMO tercero;
          // si el recibo nuevo se hizo a otro tercero (82729 HAYDEE MORA MORA ->
          // 82780 DISTR E INVERSIONES MORA MORA), se acepta solo si el valor
          // coincide al centavo, comparten una palabra del nombre y es el unico.
          const base = pool.filter(
            (d) =>
              !d.used &&
              d.tipo === leg.tipo &&
              allowed.has(d.cuenta) &&
              Math.abs(d.value - leg.value) <= VALUE_TOLERANCE &&
              Number(d.docNum) > Number(leg.docNum) &&
              sameMonth(d.date, mv.date)
          );
          const sameTercero = base.filter((d) => d.tercero === leg.tercero).sort((a, b) => Number(a.docNum) - Number(b.docNum));
          const similar = base.filter((d) => Math.abs(d.value - leg.value) < 0.01 && sharedNameTokens(d.tercero, leg.tercero) >= 1);
          const repl = sameTercero[0] ?? (similar.length === 1 ? similar[0] : undefined);
          if (!repl) continue;
          repl.used = true;
          repl.usedBy = `${fname}!${ws.name}!R${mv.row}`;
          const cell = ws.getRow(mv.row).getCell(mv.docCol);
          cell.value = repl.docNum;
          writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: repl.docNum });
          setFill(cell, FILL_MATCHED);
        }
      }
    }

    for (const { ws, moves } of sheetsData) {
      const eligibleGroup = moves.filter((mv) => isEmptyDoc(mv.docValue));
      const { resolvedRows, nAssigned: nGrp0, writes: writesGrp0 } = applyGroupTotalMatch(eligibleGroup, pool, ws, fname, ws.name, accountKey);
      stats.matchGrupo += nGrp0;
      writes.push(...writesGrp0);
      const nomatchMoves: BankMove[] = [];
      const deferredAmbiguous: { mv: BankMove; toleranceDays: number | undefined; cuentaForMatch: string | string[]; poolForMatch: SapDoc[] }[] = [];

      // Se procesa primero el movimiento cuyo mejor documento candidato esta
      // mas cerca en fecha (no por orden de fila). Si dos movimientos tienen
      // el mismo valor y solo hay un documento, se lo queda el de mejor
      // coincidencia en vez del primero que aparezca en la hoja.
      const valueCandidates = (mv: BankMove): SapDoc[] => {
        const allowed = new Set([mv.cuentaOverride ?? normAccount(accountKey)].flat());
        const tf = mv.terceroFilter ? norm(mv.terceroFilter) : null;
        const k = Math.round(mv.value);
        const out: SapDoc[] = [];
        for (let dk = -1; dk <= 1; dk++) {
          for (const d of poolByValue.get(k + dk) ?? []) {
            if (d.used || d.tipo !== mv.tipo || !allowed.has(d.cuenta)) continue;
            if (Math.abs(d.value - mv.value) > VALUE_TOLERANCE) continue;
            if (!sameMonth(d.date, mv.date)) continue;
            if (tf && !d.tercero.includes(tf)) continue;
            out.push(d);
          }
        }
        return out;
      };
      const nearestCandidateDays = (mv: BankMove): number => {
        let best = Infinity;
        for (const d of valueCandidates(mv)) best = Math.min(best, Math.abs(d.date.getTime() - mv.date.getTime()) / 86_400_000);
        return best;
      };
      // Un movimiento que trae NIT o nombre que identifica a UNO de varios
      // documentos del mismo valor (tres pagos de $6.000.000) reclama su
      // documento ANTES que los movimientos sin identidad, que despues toman
      // los que sobran; si no, un movimiento anonimo mas cercano en fecha se
      // llevaba el documento del que si traia el nombre.
      const identityDocOf = (mv: BankMove): SapDoc | null => identityDocFor(valueCandidates(mv), mv.refText);
      const orderedMoves = moves
        .map((mv) => ({
          mv,
          dist:
            !resolvedRows.has(mv.row) && isEmptyDoc(mv.docValue) && !isBankFee(mv.refText)
              ? identityDocOf(mv)
                ? -1
                : nearestCandidateDays(mv)
              : Infinity,
        }))
        .sort((a, b) => (a.dist === b.dist ? 0 : a.dist < b.dist ? -1 : 1))
        .map((x) => x.mv);

      // Pasada previa: una suma EXACTA (al centavo) de documentos del mismo
      // tercero es una evidencia mucho mas fuerte que un documento individual
      // con diferencia de centavos. Sin esta prioridad, el documento
      // individual se asigna primero a otra fila y el combo correcto queda
      // sin uno de sus miembros (82064: fila de $120.000 vs. combo
      // 82064+82066 = $452.200,00 exactos). Solo aplica si NO existe un
      // documento individual con valor exacto para esa fila.
      for (const mv of orderedMoves) {
        if (resolvedRows.has(mv.row) || !isEmptyDoc(mv.docValue) || isBankFee(mv.refText)) continue;
        const cuentaEx = mv.cuentaOverride ?? normAccount(accountKey);
        const allowedEx = new Set([cuentaEx].flat());
        const tfEx = mv.terceroFilter ? norm(mv.terceroFilter) : null;
        const poolEx = tfEx ? pool.filter((d) => d.tercero.includes(tfEx)) : pool;
        const hasExactSingle = poolEx.some(
          (d) =>
            !d.used &&
            d.tipo === mv.tipo &&
            allowedEx.has(d.cuenta) &&
            Math.abs(d.value - mv.value) < 0.005 &&
            sameMonth(d.date, mv.date)
        );
        if (hasExactSingle) continue;
        // Se agrupan los documentos disponibles por tercero y se busca la
        // suma exacta DENTRO de cada tercero (el codigo comun que usa
        // tryMultiMatch no distingue clientes en pagos recibidos).
        const byTercero = new Map<string, SapDoc[]>();
        for (const d of poolEx) {
          if (d.used || d.tipo !== mv.tipo || !allowedEx.has(d.cuenta) || !d.tercero) continue;
          if (!sameMonth(d.date, mv.date)) continue;
          if (Math.abs(d.date.getTime() - mv.date.getTime()) > 10 * 86_400_000) continue;
          if (!byTercero.has(d.tercero)) byTercero.set(d.tercero, []);
          byTercero.get(d.tercero)!.push(d);
        }
        const exactCombos: SapDoc[][] = [];
        for (const docsT of byTercero.values()) {
          if (docsT.length < 2) continue;
          if (docsT.reduce((sum, d) => sum + d.value, 0) < mv.value - 0.005) continue;
          const c = tryMultiMatch(docsT, mv.tipo, cuentaEx, mv.value, mv.date, undefined, undefined, 8, 0.005, true);
          if (c) exactCombos.push(c);
        }
        if (exactCombos.length !== 1) continue;
        const exactCombo = exactCombos[0];
        for (const d of exactCombo) {
          d.used = true;
          d.usedBy = `${fname}!${ws.name}!R${mv.row}`;
        }
        const nums = exactCombo.map((d) => d.docNum).join(", ");
        const cellEx = ws.getRow(mv.row).getCell(mv.docCol);
        cellEx.value = nums;
        writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: nums });
        setFill(cellEx, FILL_MATCHED);
        setComment(
          cellEx,
          `Suma exacta de ${exactCombo.length} documentos del mismo tercero: ${nums} = ${exactCombo.reduce((s, d) => s + d.value, 0).toFixed(2)}`
        );
        stats.matchPar++;
        resolvedRows.add(mv.row);
      }

      for (const mv of orderedMoves) {
        if (resolvedRows.has(mv.row)) continue;
        if (!isEmptyDoc(mv.docValue)) {
          // Los documentos de esta fila ya fueron reservados en la
          // pre-pasada de arriba.
          stats.yaTeniaDocumento++;
          continue;
        }
        if (isBankFee(mv.refText)) {
          stats.comisionesIgnoradas++;
          continue;
        }

        const cuentaForMatch = mv.cuentaOverride ?? normAccount(accountKey);
        let poolForMatch = pool;
        if (mv.terceroFilter) {
          const tf = norm(mv.terceroFilter);
          poolForMatch = pool.filter((d) => d.tercero.includes(tf));
        } else if (!mv.cuentaOverride) {
          // Un traslado de la fiducia solo cruza con movimientos que el banco
          // describe como fiducia, y una consignacion en efectivo nunca es un
          // traslado de la fiducia (82664: se cruzaba con "CONSIG LOCAL
          // EFECTIVO" por tener el mismo valor, en vez de "TRASLADO DE FONDO
          // DE INVERS FIDUCUENTA" del dia anterior).
          if (isCashDepositText(mv.refText)) {
            poolForMatch = pool.filter((d) => !isFiduciaDoc(d));
          } else if (isFiduciaText(mv.refText)) {
            // Solo si existe un documento de la fiducia que pueda cruzar por
            // valor y tipo; si no, el movimiento sigue con el pool completo
            // (ej. un pago a un proveedor que menciona una fiduciaria). Si el
            // banco indica CUAL fiducia es (Fiducuenta vs Fiduciaria Bogota),
            // se prefieren los documentos de ese tercero.
            const todosFiducia = pool.filter(isFiduciaDoc);
            const nombre = FIDUCIA_TERCEROS[fiduciaCodeForBankText(mv.refText) ?? ""];
            const cruzan = (d: SapDoc) => d.tipo === mv.tipo && Math.abs(d.value - mv.value) <= VALUE_TOLERANCE;
            const delTercero = nombre ? todosFiducia.filter((d) => d.tercero === nombre) : [];
            if (delTercero.some(cruzan)) poolForMatch = delTercero;
            else if (todosFiducia.some(cruzan)) poolForMatch = todosFiducia;
          }
        }

        // En Banco de Bogotá los pagos con tarjeta débito/crédito son
        // normales: SAP registra el recibo el día de la venta, pero el banco
        // solo refleja el depósito varios días después. Se usa una
        // tolerancia de fecha más amplia solo para esta cuenta.
        const toleranceDays =
          accountKey === "BANCO DE BOGOTA # 406007252" ? BOGOTA_CARD_DATE_TOLERANCE_DAYS : undefined;

        // Una suma de recibos EXACTAMENTE del mismo día es más confiable que
        // un documento individual de otro día, así que se intenta primero.
        let sameDayCombo = tryMultiMatch(poolForMatch, mv.tipo, cuentaForMatch, mv.value, mv.date, 0);
        let [candidates, how] = findCandidates(poolForMatch, mv.tipo, cuentaForMatch, mv.value, mv.date, toleranceDays);
        // Si el propio movimiento identifica (NIT/nombre) a uno de varios
        // documentos del mismo valor, ese es el documento, aunque otro este
        // mas cerca en fecha.
        const idDoc = identityDocFor(valueCandidates(mv).filter((d) => poolForMatch.includes(d)), mv.refText);
        if (idDoc && !(candidates.length === 1 && candidates[0] === idDoc)) {
          candidates = [idDoc];
          how = Math.abs(idDoc.date.getTime() - mv.date.getTime()) < 86_400_000 ? "exacta" : "tolerancia";
          sameDayCombo = null;
        }
        const cell = ws.getRow(mv.row).getCell(mv.docCol);

        if (sameDayCombo && !(candidates.length === 1 && how === "exacta")) {
          for (const d of sameDayCombo) {
            d.used = true;
            d.usedBy = `${fname}!${ws.name}!R${mv.row}`;
          }
          const nums = sameDayCombo.map((d) => d.docNum).join(", ");
          const suma = sameDayCombo.reduce((s, d) => s + d.value, 0);
          cell.value = nums;
          writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: nums });
          setFill(cell, FILL_MATCHED);
          setComment(
            cell,
            `Suma de ${sameDayCombo.length} recibos del mismo dia con la misma info detallada: ${nums} = ${suma.toFixed(2)}`
          );
          stats.matchPar++;
          continue;
        }

        if (candidates.length === 0) {
          const combo1 = tryMultiMatch(poolForMatch, mv.tipo, cuentaForMatch, mv.value, mv.date);
          if (combo1) {
            for (const d of combo1) {
              d.used = true;
              d.usedBy = `${fname}!${ws.name}!R${mv.row}`;
            }
            const nums = combo1.map((d) => d.docNum).join(", ");
            const suma = combo1.reduce((s, d) => s + d.value, 0);
            cell.value = nums;
            writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: nums });
            setFill(cell, FILL_MATCHED);
            setComment(cell, `Suma de ${combo1.length} recibos con la misma info detallada: ${nums} = ${suma.toFixed(2)}`);
            stats.matchPar++;
            continue;
          }

          const combo2 = tryMultiMatchNoCode(poolForMatch, mv.tipo, cuentaForMatch, mv.value, mv.date, 4, toleranceDays);
          if (combo2) {
            for (const d of combo2) {
              d.used = true;
              d.usedBy = `${fname}!${ws.name}!R${mv.row}`;
            }
            const nums = combo2.map((d) => d.docNum).join(", ");
            const suma = combo2.reduce((s, d) => s + d.value, 0);
            cell.value = nums;
            writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: nums });
            setFill(cell, FILL_MATCHED);
            setComment(
              cell,
              `Suma de ${combo2.length} documentos del mismo dia (sin codigo en comun) que cuadra con el valor: ${nums} = ${suma.toFixed(2)}. Revisar.`
            );
            stats.matchPar++;
            continue;
          }

          nomatchMoves.push(mv);
          continue;
        }

        if (candidates.length === 1) {
          const doc = candidates[0];
          doc.used = true;
          doc.usedBy = `${fname}!${ws.name}!R${mv.row}`;
          cell.value = doc.docNum;
          writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: doc.docNum });
          setFill(cell, FILL_MATCHED);
          if (how === "exacta") stats.matchExacto++;
          else if (how === "tolerancia") stats.matchTolerancia++;
          else stats.matchValorUnico++;
          continue;
        }

        const [bestByName] = bestByTercero(candidates, mv.refText);
        const bestDoc = bestByName ?? bestByNit(candidates, mv.refText);
        if (bestDoc) {
          bestDoc.used = true;
          bestDoc.usedBy = `${fname}!${ws.name}!R${mv.row}`;
          cell.value = bestDoc.docNum;
          writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: bestDoc.docNum });
          setFill(cell, FILL_MATCHED);
          if (how === "exacta") stats.matchExacto++;
          else stats.matchTolerancia++;
          continue;
        }

        // Candidatos empatados en valor y fecha, sin que el tercero los
        // diferencie: si TODOS corresponden al mismo tercero, son recibos
        // duplicados/interconmutables y cualquiera es una asignación válida.
        const tercerosUnicos = new Set(candidates.map((d) => d.tercero));
        if (how !== "ambiguo_lejano" && tercerosUnicos.size === 1) {
          const doc = [...candidates].sort((a, b) => a.docNum.localeCompare(b.docNum))[0];
          doc.used = true;
          doc.usedBy = `${fname}!${ws.name}!R${mv.row}`;
          cell.value = doc.docNum;
          writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: doc.docNum });
          setFill(cell, FILL_MATCHED);
          setComment(
            cell,
            `Varios documentos identicos en valor, fecha y tercero (${doc.tercero}): ${candidates
              .map((d) => d.docNum)
              .join(", ")}. Se asigno el #${doc.docNum}; cualquiera de ellos es una asignacion valida ya que son interconmutables.`
          );
          if (how === "exacta") stats.matchExacto++;
          else stats.matchTolerancia++;
          continue;
        }

        // Se difiere: otra fila puede quedarse con uno de los candidatos y
        // dejar a este movimiento con un unico documento posible (dos abonos
        // del mismo valor, dos recibos del mismo valor). Se reintenta abajo.
        deferredAmbiguous.push({ mv, toleranceDays, cuentaForMatch, poolForMatch });
      }

      // Lotes: N movimientos ambiguos del mismo valor y dia contra exactamente
      // N documentos empatados (varios pagos identicos el mismo dia a distintos
      // beneficiarios). Se reparten entre si (ver pairBatch).
      const batchDone = new Set<number>();
      // Primero por valor Y dia; luego solo por valor, pero unicamente cuando
      // los documentos empatados son del MISMO tercero (interconmutables: dos
      // traslados de $20.000.000 de la fiducia contra dos recibos identicos).
      const runBatches = (keyOf: (d: (typeof deferredAmbiguous)[number]) => string, soloMismoTercero: boolean) => {
        const batches = new Map<string, typeof deferredAmbiguous>();
        for (const d of deferredAmbiguous) {
          if (batchDone.has(d.mv.row)) continue;
          const k = keyOf(d);
          if (!batches.has(k)) batches.set(k, []);
          batches.get(k)!.push(d);
        }
        for (const group of batches.values()) {
          if (group.length < 2) continue;
          group.sort((x, y) => x.mv.date.getTime() - y.mv.date.getTime() || x.mv.row - y.mv.row);
          const first = group[0];
          const [tied] = findCandidates(first.poolForMatch, first.mv.tipo, first.cuentaForMatch, first.mv.value, first.mv.date, first.toleranceDays);
          if (tied.length !== group.length) continue;
          if (soloMismoTercero && new Set(tied.map((t) => t.tercero)).size !== 1) continue;
          tied.sort((x, y) => Number(x.docNum) - Number(y.docNum));
          const assignment = pairBatch(group.map((g) => g.mv), tied);
          for (const g of group) {
            const doc = assignment.get(g.mv.row);
            if (!doc) continue;
            doc.used = true;
            doc.usedBy = `${fname}!${ws.name}!R${g.mv.row}`;
            ws.getRow(g.mv.row).getCell(g.mv.docCol).value = doc.docNum;
            writes.push({ sheet: ws.name, row: g.mv.row, col: g.mv.docCol, value: doc.docNum });
            setFill(ws.getRow(g.mv.row).getCell(g.mv.docCol), FILL_MATCHED);
            stats.matchConteo++;
            batchDone.add(g.mv.row);
          }
        }
      };
      runBatches((d) => `${d.mv.tipo}|${Math.round(d.mv.value * 100)}|${d.mv.date.getTime()}`, false);
      runBatches((d) => `${d.mv.tipo}|${Math.round(d.mv.value * 100)}`, true);

      for (const { mv, toleranceDays, cuentaForMatch, poolForMatch } of deferredAmbiguous) {
        if (batchDone.has(mv.row)) continue;
        const [candidates2, how2] = findCandidates(poolForMatch, mv.tipo, cuentaForMatch, mv.value, mv.date, toleranceDays);
        const cell2 = ws.getRow(mv.row).getCell(mv.docCol);
        let pick: SapDoc | null = null;
        if (candidates2.length === 1) pick = candidates2[0];
        else if (candidates2.length > 1) pick = bestByTercero(candidates2, mv.refText)[0] ?? bestByNit(candidates2, mv.refText);
        if (pick) {
          pick.used = true;
          pick.usedBy = `${fname}!${ws.name}!R${mv.row}`;
          cell2.value = pick.docNum;
          writes.push({ sheet: ws.name, row: mv.row, col: mv.docCol, value: pick.docNum });
          setFill(cell2, FILL_MATCHED);
          if (how2 === "exacta") stats.matchExacto++;
          else if (how2 === "tolerancia") stats.matchTolerancia++;
          else stats.matchValorUnico++;
          continue;
        }
        const candidatosTxt = candidates2
          .slice(0, 6)
          .map((d) => `#${d.docNum} (${d.tercero})`)
          .join(", ");
        stats.ambiguos++;
        summaryRows.push({
          cuentaSap: accountKey,
          hoja: ws.name,
          fila: mv.row,
          tipo: mv.tipo,
          fecha: mv.date,
          valor: mv.value,
          estado: "AMBIGUO",
          candidatos: candidatosTxt,
        });
      }

      // Pasadas posteriores (conteo, un documento dividido en varios
      // movimientos, totales por categoria). Se corren por separado para
      // tres tipos de movimiento, porque el pool de documentos candidatos
      // cambia: un traslado de la fiducia solo cruza con documentos de la
      // fiducia; una consignacion en efectivo nunca cruza con ellos.
      const laterPasses = (moves: BankMove[], poolArg: SapDoc[]): Set<number> => {
        if (moves.length === 0) return new Set<number>();
        // Segunda pasada: puede que lo que quedó sin documento ahora sí
        // cuadre en cantidad contra los documentos que sobraron en el pool.
        const { resolvedRows: resolvedRows2, nAssigned: nPost, writes: writesPost } = applyCountMatching(
          moves, poolArg, ws, fname, ws.name, accountKey
        );
        stats.matchConteo += nPost;
        writes.push(...writesPost);

        // Tercera pasada: un solo documento SAP dividido en varios movimientos.
        const remainingMoves = moves.filter((mv) => !resolvedRows2.has(mv.row));
        const { resolvedRows: resolvedRows3, nAssigned: nRev, writes: writesRev } = applyReverseCombo(
          remainingMoves, poolArg, ws, fname, ws.name, accountKey
        );
        stats.matchInverso += nRev;
        writes.push(...writesRev);

        // Tercera pasada, ventana amplia: el banco debita varios pagos (ej. 4
        // pagos de impuesto el dia 8) y el documento unico en SAP se registra
        // dias despues (el 14). Solo se acepta si UN solo documento cuadra
        // exacto con UNA sola combinacion de movimientos (misma descripcion) y
        // sin filas en conflicto, que es lo que hace applyReverseCombo.
        const remainingWide = remainingMoves.filter((mv) => !resolvedRows3.has(mv.row));
        const { resolvedRows: resolvedRows3b, nAssigned: nRevWide, writes: writesRevWide } = applyReverseCombo(
          remainingWide, poolArg, ws, fname, ws.name, accountKey, undefined, 10
        );
        stats.matchInverso += nRevWide;
        writes.push(...writesRevWide);

        // Cuarta pasada: categorías conocidas sin correspondencia 1 a 1.
        const remainingMoves2 = remainingMoves.filter((mv) => !resolvedRows3.has(mv.row) && !resolvedRows3b.has(mv.row));
        const { resolvedRows: resolvedRows4, nAssigned: nGrp, writes: writesGrp } = applyGroupTotalMatch(
          remainingMoves2, poolArg, ws, fname, ws.name, accountKey
        );
        stats.matchGrupo += nGrp;
        writes.push(...writesGrp);

        return new Set<number>([...resolvedRows2, ...resolvedRows3, ...resolvedRows3b, ...resolvedRows4]);
      };

      const fiduciaMoves = nomatchMoves.filter((mv) => !mv.cuentaOverride && !isCashDepositText(mv.refText) && isFiduciaText(mv.refText));
      const cashMoves = nomatchMoves.filter((mv) => !mv.cuentaOverride && isCashDepositText(mv.refText));
      const otherMoves = nomatchMoves.filter((mv) => !fiduciaMoves.includes(mv) && !cashMoves.includes(mv));
      const resolvedFiducia = laterPasses(fiduciaMoves, pool.filter(isFiduciaDoc));
      // Un movimiento "de fiducia" que no cruzo con la fiducia sigue con el
      // pool completo como cualquier otro.
      const restoMoves = [...otherMoves, ...fiduciaMoves.filter((mv) => !resolvedFiducia.has(mv.row))];
      const allResolved = new Set<number>([
        ...resolvedFiducia,
        ...laterPasses(restoMoves, pool),
        ...laterPasses(cashMoves, pool.filter((d) => !isFiduciaDoc(d))),
      ]);
      for (const mv of nomatchMoves) {
        if (allResolved.has(mv.row)) continue;
        
        stats.sinDocumento++;
        summaryRows.push({
          cuentaSap: accountKey,
          hoja: ws.name,
          fila: mv.row,
          tipo: mv.tipo,
          fecha: mv.date,
          valor: mv.value,
          estado: "SIN DOCUMENTO",
          candidatos: "",
        });
      }
    }

    const outputFileName = fname.replace(/\.xlsx$/i, "_CONCILIADO.xlsx");
    const outBuffer = Buffer.from(await wb.xlsx.writeBuffer());
    results.push({ cuentaKey: accountKey, archivo: fname, outputFileName, workbookBuffer: outBuffer, writes, stats });
  }

  const unusedDocs = pool.filter((d) => !d.used);
  const resumenBuffer = await writeSummary(summaryRows, unusedDocs);

  return { results, summaryRows, unusedDocs, resumenBuffer, totalSapDocs: pool.length };
}

async function writeSummary(summaryRows: SummaryRow[], unused: SapDoc[]): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();

  const ws1 = wb.addWorksheet("Sin doc o ambiguos");
  ws1.addRow(["Cuenta SAP", "Hoja", "Fila", "Tipo", "Fecha", "Valor", "Estado", "Candidatos (si es ambiguo)"]);
  ws1.getRow(1).eachCell((c) => {
    c.font = { bold: true };
  });
  for (const row of summaryRows) {
    ws1.addRow([
      row.cuentaSap,
      row.hoja,
      row.fila,
      row.tipo,
      row.fecha.toISOString().slice(0, 10),
      row.valor,
      row.estado,
      row.candidatos,
    ]);
  }
  [32, 12, 6, 6, 12, 14, 14, 60].forEach((w, i) => {
    ws1.getColumn(i + 1).width = w;
  });

  const ws2 = wb.addWorksheet("Documentos SAP sin usar");
  ws2.addRow(["# Documento", "Fecha", "Valor", "Tercero", "Cuenta SAP", "Tipo"]);
  ws2.getRow(1).eachCell((c) => {
    c.font = { bold: true };
  });
  for (const d of unused) {
    ws2.addRow([d.docNum, d.date.toISOString().slice(0, 10), d.value, d.tercero, d.cuenta, d.tipo]);
  }
  [14, 12, 14, 40, 32, 6].forEach((w, i) => {
    ws2.getColumn(i + 1).width = w;
  });

  return Buffer.from(await wb.xlsx.writeBuffer());
}
