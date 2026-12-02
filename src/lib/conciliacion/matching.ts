import type ExcelJS from "exceljs";
import { DATE_TOLERANCE_DAYS, FILL_MATCHED, GROUP_TOTAL_CATEGORIES, MULTI_VALUE_TOLERANCE, VALUE_TOLERANCE } from "./config";
import { setComment, setFill } from "./excel-helpers";
import type { BankMove, CellWrite, MovTipo, SapDoc } from "./types";
import { combinations, daysBetween, infoCode, norm, normAccount, rangeInclusive, sameMonth, sequenceRatio } from "./utils";

export type MatchHow =
  | "exacta"
  | "tolerancia"
  | "valor_unico"
  | "mas_cercano"
  | "ambiguo_fecha"
  | "ambiguo_lejano";

/**
 * Busca TODOS los documentos que coincidan en cuenta + tipo + valor, sin
 * importar la fecha. Si hay un solo documento, ese es el match (aunque la
 * fecha esté lejos). Si hay varios, se prefiere el de fecha MÁS CERCANA,
 * siempre que sea único; si hay empate, se devuelve el grupo empatado para
 * que el desempate por tercero lo resuelva.
 */
export function findCandidates(
  pool: SapDoc[],
  tipo: MovTipo,
  cuenta: string | string[],
  valor: number,
  fecha: Date,
  toleranceDays: number = DATE_TOLERANCE_DAYS
): [SapDoc[], MatchHow | null] {
  const allowed = new Set(typeof cuenta === "string" ? [cuenta] : cuenta);
  // sameMonth evita que un documento de un mes ya cerrado se cruce contra un
  // movimiento del mes siguiente/anterior, incluso vía el desempate por
  // "valor único" que de otra forma ignora la distancia en días.
  let sameValue = pool.filter(
    (d) =>
      !d.used &&
      d.tipo === tipo &&
      allowed.has(d.cuenta) &&
      Math.abs(d.value - valor) <= VALUE_TOLERANCE &&
      sameMonth(d.date, fecha)
  );
  if (sameValue.length === 0) return [[], null];
  // Si algun documento coincide EXACTO en valor (al centavo) y otros solo
  // dentro de la tolerancia, el exacto es el candidato: dos recibos de
  // $402.570 y $402.571 contra dos movimientos de esos mismos valores quedaban
  // empatados y ninguno se descargaba (84131 / 84143).
  const exactos = sameValue.filter((d) => Math.abs(d.value - valor) < 0.005);
  if (exactos.length > 0 && exactos.length < sameValue.length) sameValue = exactos;

  if (sameValue.length === 1) {
    const diff = Math.abs(daysBetween(sameValue[0].date, fecha));
    const how: MatchHow = diff === 0 ? "exacta" : diff <= toleranceDays ? "tolerancia" : "valor_unico";
    return [sameValue, how];
  }

  sameValue.sort((a, b) => Math.abs(daysBetween(a.date, fecha)) - Math.abs(daysBetween(b.date, fecha)));
  const bestDiff = Math.abs(daysBetween(sameValue[0].date, fecha));
  const secondDiff = Math.abs(daysBetween(sameValue[1].date, fecha));
  if (bestDiff < secondDiff) {
    const how: MatchHow = bestDiff === 0 ? "exacta" : bestDiff <= toleranceDays ? "tolerancia" : "mas_cercano";
    return [[sameValue[0]], how];
  }

  const tied = sameValue.filter((d) => Math.abs(daysBetween(d.date, fecha)) === bestDiff);
  const how: MatchHow = bestDiff <= toleranceDays ? "ambiguo_fecha" : "ambiguo_lejano";
  return [tied, how];
}

/**
 * Busca combinaciones de documentos SAP (mismo tipo, misma cuenta, mismo
 * código de 'Info detallada'/Proveedor) cuya suma sea igual al valor del
 * movimiento bancario.
 */
export function tryMultiMatch(
  pool: SapDoc[],
  tipo: MovTipo,
  cuenta: string | string[],
  valor: number,
  fecha: Date,
  dateWindow?: number,
  sizes?: number[],
  maxComboSize = 8,
  tolerance: number = MULTI_VALUE_TOLERANCE,
  singleGroup = false
): SapDoc[] | null {
  const window = dateWindow !== undefined ? dateWindow : Math.max(DATE_TOLERANCE_DAYS, 10);
  const allowed = new Set(typeof cuenta === "string" ? [cuenta] : cuenta);
  const candidates = pool.filter(
    (d) =>
      !d.used &&
      d.tipo === tipo &&
      allowed.has(d.cuenta) &&
      (singleGroup || d.infoDetallada) &&
      sameMonth(d.date, fecha) &&
      Math.abs(daysBetween(d.date, fecha)) <= window
  );
  if (candidates.length < 2) return null;

  const groups = new Map<string, SapDoc[]>();
  for (const d of candidates) {
    // singleGroup: el llamador ya filtro por tercero, asi que los documentos
    // se combinan sin importar el codigo de 'Info detallada' (un mismo
    // proveedor puede pagarse con AC<nit> y PN<nit> en un solo debito).
    const code = singleGroup ? "*" : infoCode(d.infoDetallada);
    if (code) {
      if (!groups.has(code)) groups.set(code, []);
      groups.get(code)!.push(d);
    }
  }

  const found: SapDoc[][] = [];
  for (const docs of groups.values()) {
    if (docs.length < 2) continue;
    const effectiveMax = docs.length <= 10 ? maxComboSize : 3;
    const groupSizes = sizes ?? rangeInclusive(2, Math.min(docs.length, effectiveMax));
    for (const size of groupSizes) {
      if (docs.length < size) continue;
      for (const combo of combinations(docs, size)) {
        if (Math.abs(combo.reduce((s, x) => s + x.value, 0) - valor) <= tolerance) {
          found.push(combo);
        }
      }
    }
  }

  if (found.length === 0) return null;
  const minSize = Math.min(...found.map((c) => c.length));
  const best = found.filter((c) => c.length === minSize);
  return best.length === 1 ? best[0] : null;
}

/**
 * Como tryMultiMatch, pero sin exigir un código de 'Info detallada' en
 * común: solo exige EXACTA la misma fecha, cuenta y tipo. Menos selectivo,
 * así que se limita a combinaciones pequeñas.
 */
export function tryMultiMatchNoCode(
  pool: SapDoc[],
  tipo: MovTipo,
  cuenta: string | string[],
  valor: number,
  fecha: Date,
  maxComboSize = 4,
  toleranceDays: number = DATE_TOLERANCE_DAYS
): SapDoc[] | null {
  const candidates = pool.filter(
    (d) =>
      !d.used &&
      d.tipo === tipo &&
      d.cuenta === cuenta &&
      sameMonth(d.date, fecha) &&
      Math.abs(daysBetween(d.date, fecha)) <= toleranceDays
  );
  if (candidates.length < 2) return null;

  const found: SapDoc[][] = [];
  for (const size of rangeInclusive(2, Math.min(candidates.length, maxComboSize))) {
    for (const combo of combinations(candidates, size)) {
      if (Math.abs(combo.reduce((s, x) => s + x.value, 0) - valor) <= MULTI_VALUE_TOLERANCE) {
        found.push(combo);
      }
    }
  }
  if (found.length === 0) return null;
  const minSize = Math.min(...found.map((c) => c.length));
  const best = found.filter((c) => c.length === minSize);
  return best.length === 1 ? best[0] : null;
}

export function bestByTercero(candidates: SapDoc[], refText: string): [SapDoc | null, number] {
  if (!refText) return [null, 0];
  const scored: Array<[number, SapDoc]> = [];
  for (const d of candidates) {
    if (!d.tercero) continue;
    let score = sequenceRatio(d.tercero, refText);
    if (d.tercero && refText.includes(d.tercero)) score += 0.3;
    scored.push([score, d]);
  }
  if (scored.length === 0) return [null, 0];
  scored.sort((a, b) => b[0] - a[0]);
  const [bestScore, bestDoc] = scored[0];
  const secondScore = scored.length > 1 ? scored[1][0] : 0;
  if (bestScore >= 0.35 && bestScore - secondScore >= 0.1) return [bestDoc, bestScore];
  return [null, bestScore];
}

/**
 * Desempata candidatos por NIT: muchos abonos bancarios traen el NIT del
 * pagador en el detalle ("CON NIT 900204498") aunque el nombre del banco sea
 * una sigla que no se parece al tercero de SAP (ARECONSA SAS vs ARRENDAMIENTO
 * DE EQUIPOS Y CONSTRUCCIONES S A S), y el codigo de cliente de SAP lleva ese
 * mismo NIT (CN900204498-01, visible en el comentario del documento). Solo
 * decide si exactamente UN candidato coincide.
 */
export function bestByNit(candidates: SapDoc[], refText: string): SapDoc | null {
  const nits = new Set((refText.match(/\d{6,}/g) ?? []).map((n) => n.replace(/^0+/, "")));
  if (nits.size === 0) return null;
  const hits = candidates.filter((d) => {
    const codes = (d.comentario.match(/\d{6,}/g) ?? []).map((n) => n.replace(/^0+/, ""));
    return codes.some((c) => nits.has(c));
  });
  return hits.length === 1 ? hits[0] : null;
}

/**
 * Cuantos apellidos/nombres (palabras de 4+ letras) comparten el tercero de
 * SAP y el detalle del banco. Sirve para repartir un lote de documentos de
 * igual valor y fecha entre sus movimientos cuando el cruce exacto no existe.
 */
export function sharedNameTokens(tercero: string, refText: string): number {
  const tokens = (t: string) => new Set(norm(t).split(/[^A-Z0-9]+/).filter((w) => w.length >= 4));
  const a = tokens(tercero);
  let n = 0;
  for (const w of tokens(refText)) if (a.has(w)) n++;
  return n;
}

/**
 * Reparte un lote: N movimientos del mismo valor y fecha frente a EXACTAMENTE
 * N documentos del mismo valor y fecha (ej. 4 pagos de ayuda del mismo monto).
 * El conjunto es correcto; solo falta decidir el emparejamiento, que se hace
 * de forma voraz por nombres compartidos y, si no hay pistas, por orden de
 * fila y de numero de documento.
 */
export function pairBatch(moves: BankMove[], docs: SapDoc[]): Map<number, SapDoc> {
  const pairs: { mi: number; di: number; score: number }[] = [];
  moves.forEach((mv, mi) =>
    docs.forEach((d, di) =>
      pairs.push({ mi, di, score: sharedNameTokens(d.tercero, mv.refText) * 10 + sequenceRatio(d.tercero, mv.refText) })
    )
  );
  pairs.sort((x, y) => y.score - x.score || x.mi - y.mi || x.di - y.di);
  const usedM = new Set<number>();
  const usedD = new Set<number>();
  const out = new Map<number, SapDoc>();
  for (const p of pairs) {
    if (usedM.has(p.mi) || usedD.has(p.di)) continue;
    usedM.add(p.mi);
    usedD.add(p.di);
    out.set(moves[p.mi].row, docs[p.di]);
  }
  return out;
}

const GENERIC_WORDS = new Set([
  "COLOMBIA", "GRUPO", "SERVICIOS", "COMERCIAL", "CONSTRUCTORA", "INVERSIONES", "DISTRIBUIDORA", "PROVEEDORES",
  "TRASLADO", "TRANSFERENCIA", "FONDOS", "SUCURSAL", "VIRTUAL", "PRODUCTO", "CONCEPTO", "REFERENCIA", "HECHO",
  "EFECTIVO", "INTERBANC", "TRANSFER", "PAGO", "CONSIGNACION", "ABONO", "BANCO", "SOCIEDAD", "LIMITADA",
]);

/**
 * Entre documentos candidatos del MISMO valor, devuelve el que el propio
 * movimiento bancario identifica: primero por NIT (unico), luego por nombre
 * (el unico que comparte mas palabras distintivas con el detalle del banco).
 * Si el movimiento no trae identidad, devuelve null y se sigue por fecha.
 */
export function identityDocFor(candidates: SapDoc[], refText: string): SapDoc | null {
  if (candidates.length < 2) return null;
  const byNit = bestByNit(candidates, refText);
  if (byNit) return byNit;
  const tok = (t: string) => new Set(norm(t).split(/[^A-Z0-9]+/).filter((w) => w.length >= 4 && !GENERIC_WORDS.has(w)));
  const ref = tok(refText);
  const scored = candidates
    .map((d) => ({ d, n: [...tok(d.tercero)].filter((w) => ref.has(w)).length }))
    .sort((a, b) => b.n - a.n);
  if (scored[0].n >= 1 && scored[0].n > scored[1].n) return scored[0].d;
  return null;
}

/**
 * Agrupa movimientos por (tipo, cuenta, valor, filtro de tercero). Si la
 * cantidad de movimientos coincide (o casi) con la cantidad de documentos
 * SAP disponibles de ese mismo valor en la cuenta, los empareja por fecha
 * más cercana y asigna.
 */
export function applyCountMatching(
  mvsPool: BankMove[],
  pool: SapDoc[],
  ws: ExcelJS.Worksheet,
  fname: string,
  sheetName: string,
  accountKey: string,
  maxImbalance = 1
): { resolvedRows: Set<number>; nAssigned: number; writes: CellWrite[] } {
  const writes: CellWrite[] = [];
  const groups = new Map<string, BankMove[]>();
  for (const mv of mvsPool) {
    const cuentaMv = mv.cuentaOverride ?? normAccount(accountKey);
    const key = JSON.stringify([mv.tipo, cuentaMv, Math.round(mv.value * 100) / 100, mv.terceroFilter ?? null]);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(mv);
  }

  const resolvedRows = new Set<number>();
  let nAssigned = 0;

  for (const mvs of groups.values()) {
    if (mvs.length < 2) continue;
    const first = mvs[0];
    const tipoK = first.tipo;
    const cuentaK = first.cuentaOverride ?? normAccount(accountKey);
    const valK = Math.round(first.value * 100) / 100;
    const tfK = first.terceroFilter;

    let cand = pool.filter(
      (d) => !d.used && d.tipo === tipoK && d.cuenta === cuentaK && Math.abs(d.value - valK) <= VALUE_TOLERANCE
    );
    if (tfK) {
      const tf = norm(tfK);
      cand = cand.filter((d) => d.tercero.includes(tf));
    }
    if (cand.length === 0) continue;
    const diff = Math.abs(cand.length - mvs.length);
    if (diff > maxImbalance) continue;

    const remainingMvs = [...mvs];
    const remainingDocs = [...cand];
    const pairs: Array<[BankMove, SapDoc]> = [];
    while (remainingMvs.length > 0 && remainingDocs.length > 0) {
      let best: [BankMove, SapDoc] | null = null;
      let bestDist: number | null = null;
      for (const mv of remainingMvs) {
        for (const d of remainingDocs) {
          // Coincidencia de mes: un documento nunca se asigna a un movimiento
          // de otro mes.
          if (!sameMonth(d.date, mv.date)) continue;
          const dist = Math.abs(daysBetween(d.date, mv.date));
          if (bestDist === null || dist < bestDist) {
            bestDist = dist;
            best = [mv, d];
          }
        }
      }
      if (!best) break;
      pairs.push(best);
      remainingMvs.splice(remainingMvs.indexOf(best[0]), 1);
      remainingDocs.splice(remainingDocs.indexOf(best[1]), 1);
    }

    for (const [mv, doc] of pairs) {
      doc.used = true;
      doc.usedBy = `${fname}!${sheetName}!R${mv.row}`;
      const cell = ws.getRow(mv.row).getCell(mv.docCol);
      cell.value = doc.docNum;
      writes.push({ sheet: sheetName, row: mv.row, col: mv.docCol, value: doc.docNum });
      setFill(cell, FILL_MATCHED);
      const notaDesbalance = diff
        ? ` ADVERTENCIA: la cantidad de movimientos (${mvs.length}) y de documentos (${cand.length}) no era igual; revisar el/los sobrante(s).`
        : "";
      setComment(
        cell,
        `Asignado por coincidencia de cantidad: ${mvs.length} movimientos y ${cand.length} documentos con el mismo valor (${valK.toFixed(2)}) en esta cuenta durante el mes; se emparejo por fecha mas cercana (doc ${doc.date.toISOString().slice(0, 10)} vs movimiento ${mv.date.toISOString().slice(0, 10)}).${notaDesbalance}`
      );
      resolvedRows.add(mv.row);
      nAssigned++;
    }
  }

  return { resolvedRows, nAssigned, writes };
}

/**
 * Caso inverso a la suma de recibos: un solo documento SAP cuyo valor es la
 * SUMA de varios movimientos bancarios sin documento, con descripción
 * similar (mismas primeras palabras) y fecha cercana entre sí.
 */
export function applyReverseCombo(
  mvsPool: BankMove[],
  pool: SapDoc[],
  ws: ExcelJS.Worksheet,
  fname: string,
  sheetName: string,
  accountKey: string,
  sizes?: number[],
  dateWindow?: number,
  maxComboSize = 8
): { resolvedRows: Set<number>; nAssigned: number; writes: CellWrite[] } {
  const window = dateWindow !== undefined ? dateWindow : DATE_TOLERANCE_DAYS;
  const resolvedRows = new Set<number>();
  const writes: CellWrite[] = [];
  let nAssigned = 0;

  const groups = new Map<string, { tipoK: MovTipo; cuentaK: string | string[]; prefix: string; mvs: BankMove[] }>();
  for (const mv of mvsPool) {
    const cuentaMv = mv.cuentaOverride ?? normAccount(accountKey);
    const prefix = mv.refText.split(" ").slice(0, 3).join(" ");
    if (!prefix) continue;
    const key = JSON.stringify([mv.tipo, cuentaMv, prefix]);
    if (!groups.has(key)) groups.set(key, { tipoK: mv.tipo, cuentaK: cuentaMv, prefix, mvs: [] });
    groups.get(key)!.mvs.push(mv);
  }

  for (const { tipoK, cuentaK, prefix, mvs } of groups.values()) {
    if (mvs.length < 2) continue;
    const docsCand = pool.filter((d) => !d.used && d.tipo === tipoK && d.cuenta === cuentaK);
    if (docsCand.length === 0) continue;

    const effectiveMax = mvs.length <= 10 ? maxComboSize : 3;
    const groupSizes = sizes ?? rangeInclusive(2, Math.min(mvs.length, effectiveMax));
    const found: Array<[SapDoc, BankMove[]]> = [];

    // Grupos grandes (mas de effectiveMax movimientos): no se prueban todas las
    // combinaciones, pero si el TOTAL de todo el grupo cuadra exacto con un
    // documento, es el documento dividido en todos esos movimientos (ej. un
    // pago PSE a la Gobernacion que el banco debita en 12 partidas).
    if (mvs.length > effectiveMax) {
      const times = mvs.map((m) => m.date.getTime());
      if (Math.round((Math.max(...times) - Math.min(...times)) / 86_400_000) <= window) {
        const totalAll = mvs.reduce((sum, m) => sum + m.value, 0);
        const whole = docsCand.filter(
          (d) =>
            Math.abs(d.value - totalAll) <= MULTI_VALUE_TOLERANCE &&
            Math.abs(daysBetween(d.date, mvs[0].date)) <= window &&
            sameMonth(d.date, mvs[0].date)
        );
        if (whole.length === 1) found.push([whole[0], mvs]);
      }
    }

    for (const size of groupSizes) {
      if (mvs.length < size) continue;
      for (const combo of combinations(mvs, size)) {
        const times = combo.map((m) => m.date.getTime());
        const maxT = Math.max(...times);
        const minT = Math.min(...times);
        if (Math.round((maxT - minT) / 86_400_000) > window) continue;
        const total = combo.reduce((s, m) => s + m.value, 0);
        for (const d of docsCand) {
          if (Math.abs(daysBetween(d.date, combo[0].date)) > window) continue;
          if (!sameMonth(d.date, combo[0].date)) continue;
          if (Math.abs(d.value - total) <= MULTI_VALUE_TOLERANCE) {
            found.push([d, combo]);
          }
        }
      }
    }

    const docCounts = new Map<SapDoc, number>();
    for (const [d] of found) docCounts.set(d, (docCounts.get(d) ?? 0) + 1);
    const candidatesF = found.filter(([d]) => docCounts.get(d) === 1);

    const rowOwner = new Map<number, BankMove[]>();
    const rowConflict = new Set<number>();
    for (const [, combo] of candidatesF) {
      for (const mvr of combo) {
        if (rowOwner.has(mvr.row) && rowOwner.get(mvr.row) !== combo) {
          rowConflict.add(mvr.row);
        }
        rowOwner.set(mvr.row, combo);
      }
    }

    const finalCombos = candidatesF.filter(([, combo]) => !combo.some((mvr) => rowConflict.has(mvr.row)));

    for (const [doc, combo] of finalCombos) {
      doc.used = true;
      const valoresTxt = combo.map((m) => m.value.toFixed(2)).join(", ");
      for (const mv of combo) {
        doc.usedBy = `${fname}!${sheetName}!R${mv.row}`;
        const cell = ws.getRow(mv.row).getCell(mv.docCol);
        cell.value = doc.docNum;
        writes.push({ sheet: sheetName, row: mv.row, col: mv.docCol, value: doc.docNum });
        setFill(cell, FILL_MATCHED);
        setComment(
          cell,
          `Documento SAP #${doc.docNum} (valor ${doc.value.toFixed(2)}) dividido en ${combo.length} movimientos bancarios con descripcion similar ('${prefix}'): ${valoresTxt}.`
        );
        resolvedRows.add(mv.row);
      }
      nAssigned += combo.length;
    }
  }

  return { resolvedRows, nAssigned, writes };
}

/**
 * Para categorias conocidas (GROUP_TOTAL_CATEGORIES): agrupa documentos SAP
 * y movimientos bancarios sin documento por (cuenta, fecha); si el TOTAL de
 * un grupo de documentos de un dia coincide con el total de un grupo de
 * movimientos de OTRO dia dentro de la tolerancia (el retiro real en el
 * cajero suele ocurrir unos dias despues de que el reembolso se registra
 * en SAP), asigna TODOS los numeros de documento a CADA movimiento bancario
 * del grupo (no hay correspondencia uno-a-uno clara).
 */
export function applyGroupTotalMatch(
  nomatchMoves: BankMove[],
  pool: SapDoc[],
  ws: ExcelJS.Worksheet,
  fname: string,
  sheetName: string,
  accountKey: string,
  dateToleranceDays: number = 5
): { resolvedRows: Set<number>; nAssigned: number; writes: CellWrite[] } {
  const resolvedRows = new Set<number>();
  const writes: CellWrite[] = [];
  let nAssigned = 0;

  for (const [categoria, keywords] of Object.entries(GROUP_TOTAL_CATEGORIES)) {
    const docsByKey = new Map<string, SapDoc[]>();
    for (const d of pool) {
      if (!d.used && d.categoria === categoria) {
        const key = JSON.stringify([d.cuenta, d.date.getTime()]);
        if (!docsByKey.has(key)) docsByKey.set(key, []);
        docsByKey.get(key)!.push(d);
      }
    }

    const movesByKey = new Map<string, BankMove[]>();
    for (const mv of nomatchMoves) {
      const cuentaMv = mv.cuentaOverride ?? normAccount(accountKey);
      const ref = mv.refText;
      if (keywords.some((kw) => ref.includes(kw))) {
        const key = JSON.stringify([cuentaMv, mv.date.getTime()]);
        if (!movesByKey.has(key)) movesByKey.set(key, []);
        movesByKey.get(key)!.push(mv);
      }
    }

    const usedDocKeys = new Set<string>();
    const usedMoveKeys = new Set<string>();

    for (const [docKey, docs] of docsByKey.entries()) {
      if (usedDocKeys.has(docKey)) continue;
      const [docCuenta, docDateMs] = JSON.parse(docKey) as [string, number];
      const docTotal = docs.reduce((s, d) => s + d.value, 0);

      let bestMoveKey: string | null = null;
      let bestDiff = Infinity;
      for (const [moveKey, mvs] of movesByKey.entries()) {
        if (usedMoveKeys.has(moveKey)) continue;
        const [mvCuenta, mvDateMs] = JSON.parse(moveKey) as [string, number];
        if (normAccount(mvCuenta) !== normAccount(docCuenta)) continue;
        if (!sameMonth(new Date(mvDateMs), new Date(docDateMs))) continue;
        const diffDays = Math.abs(mvDateMs - docDateMs) / 86_400_000;
        if (diffDays > dateToleranceDays) continue;
        const mvTotal = mvs.reduce((s, m) => s + m.value, 0);
        if (Math.abs(docTotal - mvTotal) > MULTI_VALUE_TOLERANCE) continue;
        if (diffDays < bestDiff) {
          bestDiff = diffDays;
          bestMoveKey = moveKey;
        }
      }

      if (!bestMoveKey) continue;
      const mvs = movesByKey.get(bestMoveKey)!;
      usedDocKeys.add(docKey);
      usedMoveKeys.add(bestMoveKey);

      const docNums = docs.map((d) => d.docNum).join(", ");
      const mvTotal = mvs.reduce((s, m) => s + m.value, 0);
      for (const d of docs) d.used = true;
      for (const mv of mvs) {
        docs[0].usedBy = `${fname}!${sheetName}!R${mv.row}`;
        const cell = ws.getRow(mv.row).getCell(mv.docCol);
        cell.value = docNums;
        writes.push({ sheet: sheetName, row: mv.row, col: mv.docCol, value: docNums });
        setFill(cell, FILL_MATCHED);
        setComment(
          cell,
          `Categoria '${categoria}': ${docs.length} documentos SAP (${docNums}, total ${docTotal.toFixed(2)}) financian en conjunto ${mvs.length} movimientos bancarios (total ${mvTotal.toFixed(2)}), con hasta ${dateToleranceDays} dias de diferencia entre el registro en SAP y el movimiento real. No hay correspondencia 1 a 1 clara, se listan todos los documentos en cada movimiento.`
        );
        resolvedRows.add(mv.row);
        nAssigned++;
      }
    }
  }

  return { resolvedRows, nAssigned, writes };
}
