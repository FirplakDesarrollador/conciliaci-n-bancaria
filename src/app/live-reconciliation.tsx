import { TRANSFER_ACCOUNT_NAMES, ACCOUNT_MAP, MANUAL_CUENTA_OVERRIDES, GROUP_TOTAL_CATEGORIES } from "@/lib/conciliacion/config";
import { listDriveFiles, downloadDriveFile, updateExcelCellsBatch } from "@/lib/graph/sharepoint";
import ExcelJS from "exceljs";
import { findHeaderRowAndCols, READERS, REQUIRED_HEADERS_HINT, fixCompensacionDates } from "@/lib/conciliacion/readers";
import LiveReconciliationClient from "./live-reconciliation-client";

export default async function LiveReconciliation({
  sapPayments,
  vendorPayments,
}: {
  sapPayments: any[];
  vendorPayments: any[];
}) {
  // Almacenamos el DocNum, el valor, fecha, si es en USD, tipo (IN/OUT) y la
  // categoria (derivada de Remarks, ej. "CAJA MENOR") para el cruce por
  // categorias conocidas (GROUP_TOTAL_CATEGORIES) mas adelante.
  const bankMap = new Map<string, { docNum: number, value: number, isUSD: boolean, date: Date, tipo: "IN" | "OUT", categoria: string, tercero: string }[]>();

  const processPayment = (payment: any, isIncoming: boolean) => {
    if (!payment.DocNum) return;

    const isGlobalUSD = payment.DocCurrency === 'USD' && payment.DocRate > 0;
    const categoria = String(payment.Remarks || "").toUpperCase().trim();

    // Función auxiliar para agregar el leg (pata) del movimiento
    const addLeg = (accountCode: string, localVal: number, fcVal: number | null, legTipo: "IN" | "OUT", bankNameOverride?: string) => {
      const bankName = bankNameOverride || TRANSFER_ACCOUNT_NAMES[accountCode] || accountCode;
      if (!bankMap.has(bankName)) {
        bankMap.set(bankName, []);
      }
      
      const isMiami = bankName.includes("MIAMI");
      
      let finalVal = localVal;
      let finalIsUSD = false;
      
      if (isMiami) {
        if (fcVal && fcVal > 0) {
           finalVal = fcVal;
           finalIsUSD = true;
        } else if (isGlobalUSD) {
           finalVal = localVal / payment.DocRate;
           finalIsUSD = true;
        }
      }
      
      if (finalVal > 0) {
        bankMap.get(bankName)!.push({
          docNum: payment.DocNum,
          value: finalVal,
          isUSD: finalIsUSD,
          date: new Date(payment.DocDate),
          tipo: legTipo,
          categoria,
          tercero: String(payment.U_DescripTercero || payment.CardName || "").trim().toUpperCase()
        });
      }
    };

    // 1. Procesar la cuenta principal
    const mainAcc = payment.TransferAccount || payment.CashAccount;
    if (mainAcc) {
      const mainVal = payment.TransferSum || payment.CashSum || 0;
      const hasPaymentAccounts = payment.PaymentAccounts && payment.PaymentAccounts.length > 0;
      // Si SAP ya trae las líneas de PaymentAccounts (ej. traslados a
      // Fiducia), esas líneas son la pata real contra la cual concilia el
      // banco; forzar el override aquí también duplicaría el documento con
      // un leg fantasma (IN) que nunca va a cruzar contra ningún movimiento.
      const bankNameOverride = hasPaymentAccounts ? undefined : MANUAL_CUENTA_OVERRIDES[String(payment.DocNum)];
      addLeg(mainAcc, mainVal, null, isIncoming ? "IN" : "OUT", bankNameOverride);
    }

    // 2. Procesar las líneas de pago adicionales
    if (payment.PaymentAccounts && payment.PaymentAccounts.length > 0) {
      for (const pa of payment.PaymentAccounts) {
        if (pa.AccountCode && pa.SumPaid) {
           addLeg(pa.AccountCode, pa.SumPaid, pa.SumPaidFC, isIncoming ? "OUT" : "IN");
        }
      }
    }
  };

  sapPayments.forEach(p => processPayment(p, true));
  vendorPayments.forEach(p => processPayment(p, false));

  let filesInSharepoint: string[] = [];
  try {
    filesInSharepoint = await listDriveFiles();
  } catch (error) {
    console.error("Error fetching sharepoint files:", error);
  }

  const normalizeStr = (s: string) =>
    s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^A-Z0-9]/gi, "").toUpperCase();

  const sameMonth = (a: Date, b: Date) =>
    a.getUTCFullYear() === b.getUTCFullYear() && a.getUTCMonth() === b.getUTCMonth();

  // Una celda con documento ya puede traer un solo numero o una combinacion
  // ("81073, 81074", "81216-81217"); se extraen todos los numeros que
  // contenga para poder marcar esos documentos como usados.
  const extractDocNums = (v: unknown): number[] => {
    if (v === null || v === undefined || v === "") return [];
    const matches = String(v).match(/\d+/g);
    return matches ? matches.map(Number) : [];
  };

  // 1. Identificar qué archivos necesitamos descargar y procesar
  const filesToDownload = new Set<string>();
  const bankAccountEntries = new Map<string, any>();

  Array.from(bankMap.keys()).forEach((bank) => {
    const accountEntry = Object.entries(ACCOUNT_MAP).find(([key]) => 
      normalizeStr(key) === normalizeStr(bank) || 
      normalizeStr(bank).includes(normalizeStr(key)) || 
      normalizeStr(key).includes(normalizeStr(bank))
    );
    if (accountEntry) {
      bankAccountEntries.set(bank, accountEntry);
      const configInfo = accountEntry[1];
      if (filesInSharepoint.includes(configInfo.file)) {
        filesToDownload.add(configInfo.file);
      }
    }
  });

  // 2. Descargar y parsear los Excels
  const bankMovements = new Map<string, any[]>(); // archivo -> BankMove[]
  
  await Promise.allSettled(Array.from(filesToDownload).map(async (fileName) => {
    try {
      const buffer = await downloadDriveFile(fileName);
      const wb = new ExcelJS.Workbook();
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      await wb.xlsx.load(buffer as any);

      // Usamos el format desde ACCOUNT_MAP para encontrar el formato correcto
      const configEntry = Object.values(ACCOUNT_MAP).find(v => v.file === fileName);
      if (!configEntry) return;

      const format = configEntry.format;
      // Fechas con dia y mes invertidos al cargar el extracto.
      fixCompensacionDates(wb, format !== "compensacion");

      const reader = READERS[format];
      const hint = REQUIRED_HEADERS_HINT[format];
      const allMoves: any[] = [];

      for (const ws of wb.worksheets) {
        const found = findHeaderRowAndCols(ws, hint);
        if (!found) continue;
        
        const moves = reader(ws, found.headers, found.headerRow);
        allMoves.push(...moves);
      }
      
      bankMovements.set(fileName, allMoves);
    } catch (e) {
      console.error(`Error downloading/parsing ${fileName}:`, e);
    }
  }));

  const bankList = Array.from(bankMap.entries()).map(([bank, docs]) => {
    const accountEntry = bankAccountEntries.get(bank);
    let status = "NO MAPEADO";
    let statusColor = "bg-slate-100 text-slate-800";
    let fileMoves: any[] = [];
    const configInfo = accountEntry ? accountEntry[1] : undefined;
    const preUsedDocNums = new Set<number>();

    if (accountEntry) {
      if (filesInSharepoint.includes(configInfo.file)) {
        status = "ENCONTRADO EN SHAREPOINT";
        statusColor = "bg-emerald-100 text-emerald-800 border-emerald-200";
        // Solo se ofrecen como candidatas las filas que AÚN no tienen un
        // número de documento escrito en el Excel. Si no se excluyen aquí,
        // una fila ya conciliada en una corrida anterior puede volver a
        // "matchear" contra un documento SAP distinto de otro día que
        // coincida en valor (ej. anticipos redondos que se repiten), dejando
        // el mismo documento SAP asociado a dos movimientos con fechas
        // distintas.
        const allMoves = bankMovements.get(configInfo.file) || [];
        const isEmptyMove = (m: any) => m.docValue === null || m.docValue === undefined || m.docValue === "";
        fileMoves = allMoves.filter(isEmptyMove);
        // Las filas que YA tienen documento deben "gastar" ese documento del
        // pool: si no se marca aquí, el mismo documento (de este mes o de un
        // mes ya cerrado) sigue disponible y puede terminar asignado también
        // a otro movimiento con el mismo valor.
        for (const m of allMoves) {
          if (!isEmptyMove(m)) {
            for (const n of extractDocNums(m.docValue)) preUsedDocNums.add(n);
          }
        }
      } else {
        status = "FALTA EXCEL EN SHAREPOINT";
        statusColor = "bg-amber-100 text-amber-800 border-amber-200";
      }
    } else {
      status = "NO MAPEADO";
      statusColor = "bg-slate-100 text-slate-600 border-slate-200";
    }

    const processedDocs: any[] = [];
    const usedDocs = new Set<number>(preUsedDocNums);
    const usedBankMoves = new Set<any>();

    // Pass 0: sumas EXACTAS (al centavo) de documentos del mismo tercero. Es
    // una evidencia mas fuerte que un documento individual con centavos de
    // diferencia; sin esta prioridad, el individual se asigna primero a otra
    // fila y el combo correcto queda sin uno de sus miembros. Solo aplica si
    // NO hay un documento individual con valor exacto para ese movimiento.
    for (const m of fileMoves) {
      if (usedBankMoves.has(m)) continue;
      const pending = docs.filter((d: any) => !usedDocs.has(d.docNum) && d.tipo === m.tipo && sameMonth(d.date, m.date));
      if (pending.some((d: any) => Math.abs(d.value - m.value) < 0.005)) continue;

      const byTercero = new Map<string, any[]>();
      for (const d of pending) {
        if (!d.tercero) continue;
        if (Math.abs(d.date.getTime() - m.date.getTime()) > 10 * 24 * 60 * 60 * 1000) continue;
        if (!byTercero.has(d.tercero)) byTercero.set(d.tercero, []);
        byTercero.get(d.tercero)!.push(d);
      }

      const exactCombos: any[][] = [];
      for (const docsT of byTercero.values()) {
        if (docsT.length < 2 || docsT.length > 12) continue;
        if (docsT.reduce((sum: number, d: any) => sum + d.value, 0) < m.value - 0.005) continue;
        const pick = (start: number, chosen: any[], size: number): any[][] => {
          if (chosen.length === size) {
            return Math.abs(chosen.reduce((sum: number, d: any) => sum + d.value, 0) - m.value) < 0.005 ? [chosen] : [];
          }
          const out: any[][] = [];
          for (let i = start; i < docsT.length; i++) out.push(...pick(i + 1, [...chosen, docsT[i]], size));
          return out;
        };
        for (let size = 2; size <= Math.min(4, docsT.length); size++) {
          const found = pick(0, [], size);
          if (found.length === 1) { exactCombos.push(found[0]); break; }
          if (found.length > 1) break;
        }
      }
      if (exactCombos.length !== 1) continue;

      const combo = exactCombos[0];
      combo.forEach((d: any) => usedDocs.add(d.docNum));
      usedBankMoves.add(m);
      processedDocs.push({
        isCombo: true, docs: combo, value: m.value, isMatch: true,
        date: combo[0].date, isUSD: combo[0].isUSD, isFilled: false,
        excelFile: configInfo ? configInfo.file : undefined,
        sheetName: m.sheet,
        excelRow: m.row,
        excelCol: m.docCol
      });
    }

    // Pass 1: Individual matches
    for (const doc of docs) {
      if (usedDocs.has(doc.docNum)) continue;
      if (fileMoves.length > 0) {
        // Encontrar candidatos con el mismo valor, el mismo mes calendario y
        // una diferencia de fecha de max 10 días. La restricción de mismo
        // mes evita que un documento de un mes ya cerrado se cruce contra un
        // movimiento del mes siguiente solo porque cae dentro de los 10 días.
        const candidates = fileMoves.filter(m =>
          !usedBankMoves.has(m) &&
          m.tipo === doc.tipo &&
          Math.abs(m.value - doc.value) < 1 &&
          sameMonth(m.date, doc.date) &&
          Math.abs(m.date.getTime() - doc.date.getTime()) <= 10 * 24 * 60 * 60 * 1000
        );

        if (candidates.length > 0) {
          // Ordenar por cercanía de fecha
          candidates.sort((a, b) => 
            Math.abs(a.date.getTime() - doc.date.getTime()) - Math.abs(b.date.getTime() - doc.date.getTime())
          );
          const match = candidates[0];
          usedDocs.add(doc.docNum);
          usedBankMoves.add(match);
          const isFilled = match.docValue !== null && match.docValue !== undefined && match.docValue !== "";
          processedDocs.push({ 
              isCombo: false, docs: [doc], value: doc.value, isMatch: true, 
              date: doc.date, isUSD: doc.isUSD, isFilled,
              excelFile: configInfo ? configInfo.file : undefined,
              sheetName: match.sheet,
              excelRow: match.row,
              excelCol: match.docCol
          });
        }
      }
    }

    // Pass 1.5: Valor único, sin límite de días DENTRO del mismo mes. Un
    // recibo a veces se elabora en SAP varios días después del movimiento
    // real en el banco (o al revés) — más allá de los 10 días de la Pass 1.
    // Si, ignorando cuántos días de diferencia hay (pero exigiendo que caigan
    // en el mismo mes calendario, para no reabrir un mes ya cerrado), queda
    // exactamente UN documento sin usar de este valor+tipo y exactamente UN
    // movimiento bancario sin usar del mismo valor+tipo, no hay ambigüedad
    // posible y se asume que son el mismo.
    for (const doc of docs) {
      if (usedDocs.has(doc.docNum)) continue;
      if (fileMoves.length === 0) continue;

      const sameValueDocs = docs.filter(d => !usedDocs.has(d.docNum) && d.tipo === doc.tipo && Math.abs(d.value - doc.value) < 1);
      const sameValueMoves = fileMoves.filter(m => !usedBankMoves.has(m) && m.tipo === doc.tipo && Math.abs(m.value - doc.value) < 1 && sameMonth(m.date, doc.date));

      if (sameValueDocs.length === 1 && sameValueMoves.length === 1) {
        const match = sameValueMoves[0];
        usedDocs.add(doc.docNum);
        usedBankMoves.add(match);
        const isFilled = match.docValue !== null && match.docValue !== undefined && match.docValue !== "";
        processedDocs.push({
            isCombo: false, docs: [doc], value: doc.value, isMatch: true,
            date: doc.date, isUSD: doc.isUSD, isFilled,
            excelFile: configInfo ? configInfo.file : undefined,
            sheetName: match.sheet,
            excelRow: match.row,
            excelCol: match.docCol
        });
      }
    }

    // Pass 2: Combo matches (size 2 to 3)
    const unusedDocs = docs.filter(d => !usedDocs.has(d.docNum));
    const unusedBankMoves = fileMoves.filter(m => !usedBankMoves.has(m));

    // Antes el límite era 50 y las combinaciones se recalculaban desde cero
    // en cada vuelta del while (mucho más lento cuanto más grande el
    // límite). Ahora se calculan UNA sola vez y cada vuelta solo filtra
    // cuáles siguen sin usar, así que se puede subir el límite sin que el
    // tiempo de cómputo se dispare.
    const MAX_COMBO_DOCS = 150;

    if (unusedDocs.length > 0 && unusedDocs.length <= MAX_COMBO_DOCS && unusedBankMoves.length > 0) {
      const getCombinations = function* (elements: any[], length: number): IterableIterator<any[]> {
        if (length === 1) {
          for (const el of elements) yield [el];
          return;
        }
        for (let i = 0; i <= elements.length - length; i++) {
          const head = elements.slice(i, i + 1);
          const tailCombs = getCombinations(elements.slice(i + 1), length - 1);
          for (const tail of tailCombs) {
            yield head.concat(tail);
          }
        }
      };

      const allCombos: { combo: any[]; sum: number }[] = [];
      for (let size = 2; size <= Math.min(3, unusedDocs.length); size++) {
        for (const combo of getCombinations(unusedDocs, size)) {
          allCombos.push({ combo, sum: combo.reduce((acc: number, d: any) => acc + d.value, 0) });
        }
      }

      const usedInCombo = new Set<number>();
      const findComboMatch = () => {
         for (const m of unusedBankMoves) {
            if (usedBankMoves.has(m)) continue;
            for (const { combo, sum } of allCombos) {
                if (combo.some((d: any) => usedInCombo.has(d.docNum))) continue;
                // Verificar que todos los docs del combo tienen el mismo tipo
                // que el movimiento bancario y caen en el mismo mes calendario
                // (no se suman documentos de un mes ya cerrado).
                const sameTipo = combo.every((d: any) => d.tipo === m.tipo);
                const sameMonthAsMove = combo.every((d: any) => sameMonth(d.date, m.date));
                if (sameTipo && sameMonthAsMove && Math.abs(sum - m.value) < 1 && Math.abs(combo[0].date.getTime() - m.date.getTime()) <= 10 * 24 * 60 * 60 * 1000) {
                    return { combo, m };
                }
            }
         }
         return null;
      };

      let comboMatch = findComboMatch();
      while (comboMatch) {
         const { combo, m } = comboMatch;
         combo.forEach(d => { usedDocs.add(d.docNum); usedInCombo.add(d.docNum); });
         usedBankMoves.add(m);

         const isFilled = m.docValue !== null && m.docValue !== undefined && m.docValue !== "";
         processedDocs.push({
             isCombo: true,
             docs: combo,
             value: m.value, // sum value
             isMatch: true,
             date: combo[0].date,
             isUSD: combo[0].isUSD,
             isFilled,
             excelFile: configInfo ? configInfo.file : undefined,
             sheetName: m.sheet,
             excelRow: m.row,
             excelCol: m.docCol
         });

         comboMatch = findComboMatch();
      }
    }

    // Pass 2.5: Combo inverso — un solo documento (ej. un pago de impuestos)
    // que el banco reparte en varios movimientos con descripcion similar.
    // Simetrico a la Pass 2, pero la suma es del lado del banco: se agrupan
    // los movimientos sin usar por las primeras palabras de su descripcion
    // y se busca una combinacion cuya suma sea igual al valor de algun
    // documento sin usar (y solo de ese documento, para evitar ambiguedad).
    {
      const getCombinationsRev = function* (elements: any[], length: number): IterableIterator<any[]> {
        if (length === 1) {
          for (const el of elements) yield [el];
          return;
        }
        for (let i = 0; i <= elements.length - length; i++) {
          const head = elements.slice(i, i + 1);
          const tailCombs = getCombinationsRev(elements.slice(i + 1), length - 1);
          for (const tail of tailCombs) {
            yield head.concat(tail);
          }
        }
      };

      const MAX_REVERSE_GROUP = 12;

      const findReverseMatch = () => {
        const remainingMoves = fileMoves.filter(m => !usedBankMoves.has(m));
        const groups = new Map<string, any[]>();
        for (const m of remainingMoves) {
          const prefix = (m.refText || "").split(" ").slice(0, 3).join(" ");
          if (!prefix) continue;
          if (!groups.has(prefix)) groups.set(prefix, []);
          groups.get(prefix)!.push(m);
        }

        for (const groupMoves of groups.values()) {
          if (groupMoves.length < 2 || groupMoves.length > MAX_REVERSE_GROUP) continue;
          const tipo = groupMoves[0].tipo;
          if (!groupMoves.every(m => m.tipo === tipo)) continue;

          for (let size = 2; size <= groupMoves.length; size++) {
            for (const combo of getCombinationsRev(groupMoves, size)) {
              const sum = combo.reduce((acc: number, m: any) => acc + m.value, 0);
              const matchingDocs = docs.filter((d: any) =>
                !usedDocs.has(d.docNum) &&
                d.tipo === tipo &&
                Math.abs(d.value - sum) < 1 &&
                sameMonth(d.date, combo[0].date)
              );
              if (matchingDocs.length === 1) {
                return { doc: matchingDocs[0], combo };
              }
            }
          }
        }
        return null;
      };

      let reverseMatch = findReverseMatch();
      while (reverseMatch) {
        const { doc, combo } = reverseMatch;
        usedDocs.add(doc.docNum);
        combo.forEach((m: any) => usedBankMoves.add(m));

        combo.forEach((m: any) => {
          const isFilled = m.docValue !== null && m.docValue !== undefined && m.docValue !== "";
          processedDocs.push({
            isCombo: false,
            docs: [doc],
            value: m.value,
            isMatch: true,
            date: doc.date,
            isUSD: doc.isUSD,
            isFilled,
            excelFile: configInfo ? configInfo.file : undefined,
            sheetName: m.sheet,
            excelRow: m.row,
            excelCol: m.docCol
          });
        });

        reverseMatch = findReverseMatch();
      }
    }

    // Pass 2.7: Categorias conocidas (GROUP_TOTAL_CATEGORIES) — un grupo de
    // documentos de una categoria (ej. reembolsos de "CAJA MENOR") financia
    // en conjunto un grupo de movimientos bancarios con palabras clave
    // asociadas (ej. "CAJERO"/"RETIRO"), sin correspondencia uno a uno. El
    // retiro real en el cajero suele ocurrir unos dias despues de que el
    // reembolso se registra en SAP, por eso se permite una tolerancia de
    // fecha (a diferencia de un cruce exacto por el mismo dia).
    {
      const GROUP_TOTAL_DATE_TOLERANCE_DAYS = 5;

      for (const [categoria, keywords] of Object.entries(GROUP_TOTAL_CATEGORIES)) {
        const docsByDate = new Map<string, any[]>();
        for (const doc of docs) {
          if (usedDocs.has(doc.docNum)) continue;
          if (doc.categoria !== categoria) continue;
          const key = doc.date.toISOString().slice(0, 10);
          if (!docsByDate.has(key)) docsByDate.set(key, []);
          docsByDate.get(key)!.push(doc);
        }

        const movesByDate = new Map<string, any[]>();
        for (const m of fileMoves) {
          if (usedBankMoves.has(m)) continue;
          const ref = (m.refText || "").toUpperCase();
          if (!keywords.some((kw: string) => ref.includes(kw))) continue;
          const key = m.date.toISOString().slice(0, 10);
          if (!movesByDate.has(key)) movesByDate.set(key, []);
          movesByDate.get(key)!.push(m);
        }

        const usedDocDates = new Set<string>();
        const usedMoveDates = new Set<string>();

        for (const [docDateKey, docsInDay] of docsByDate) {
          if (usedDocDates.has(docDateKey)) continue;
          const docTotal = docsInDay.reduce((s: number, d: any) => s + d.value, 0);
          const docDateObj = docsInDay[0].date;

          let best: string | null = null;
          let bestDiff = Infinity;
          for (const [moveDateKey, movesInDay] of movesByDate) {
            if (usedMoveDates.has(moveDateKey)) continue;
            const moveDateObj = movesInDay[0].date;
            if (!sameMonth(moveDateObj, docDateObj)) continue;
            const diffDays = Math.abs(moveDateObj.getTime() - docDateObj.getTime()) / (24 * 60 * 60 * 1000);
            if (diffDays > GROUP_TOTAL_DATE_TOLERANCE_DAYS) continue;
            const moveTotal = movesInDay.reduce((s: number, m: any) => s + m.value, 0);
            if (Math.abs(docTotal - moveTotal) >= 1) continue;
            if (diffDays < bestDiff) {
              bestDiff = diffDays;
              best = moveDateKey;
            }
          }

          if (best) {
            const movesInDay = movesByDate.get(best)!;
            usedDocDates.add(docDateKey);
            usedMoveDates.add(best);
            docsInDay.forEach((d: any) => usedDocs.add(d.docNum));
            movesInDay.forEach((m: any) => usedBankMoves.add(m));

            for (const m of movesInDay) {
              const isFilled = m.docValue !== null && m.docValue !== undefined && m.docValue !== "";
              processedDocs.push({
                isCombo: true,
                docs: docsInDay,
                value: m.value,
                isMatch: true,
                date: docDateObj,
                isUSD: docsInDay[0].isUSD,
                isFilled,
                excelFile: configInfo ? configInfo.file : undefined,
                sheetName: m.sheet,
                excelRow: m.row,
                excelCol: m.docCol
              });
            }
          }
        }
      }
    }

    // Pass 3: Unmatched remaining. Se recalcula desde `docs` filtrando por
    // usedDocs (la fuente de verdad actualizada por todas las pasadas)
    // en vez de reusar el arreglo unusedDocs, que ya no se muta in-place.
    for (const doc of docs) {
      if (usedDocs.has(doc.docNum)) continue;
      processedDocs.push({ isCombo: false, docs: [doc], value: doc.value, isMatch: false, date: doc.date, isUSD: doc.isUSD, isFilled: false });
    }

    return { bank, docs: processedDocs, status, statusColor };
  });

  // Auto-sync: a partir del 2026-09-14 este paso deja de depender de que
  // alguien haga clic en "Sincronizar" en el dashboard. Todo lo que las
  // pasadas anteriores ya identificaron como match sin ambiguedad
  // (isMatch=true) y que aun no tiene numero en el Excel (isFilled=false)
  // se escribe aqui mismo, en cada carga de la pagina, agrupado por archivo.
  const colToLetter = (columnNumber: number): string => {
    let temp: number, letter = "";
    while (columnNumber > 0) {
      temp = (columnNumber - 1) % 26;
      letter = String.fromCharCode(temp + 65) + letter;
      columnNumber = (columnNumber - temp - 1) / 26;
    }
    return letter;
  };

  const itemsByFile = new Map<string, { sheetName: string; cellAddress: string; value: string; color: string; docGroup: any }[]>();
  for (const bankEntry of bankList) {
    for (const docGroup of bankEntry.docs) {
      if (docGroup.isMatch && !docGroup.isFilled && docGroup.excelFile && docGroup.sheetName && docGroup.excelRow && docGroup.excelCol) {
        const docNumStr = docGroup.docs.map((d: any) => d.docNum).join("-");
        if (!itemsByFile.has(docGroup.excelFile)) itemsByFile.set(docGroup.excelFile, []);
        itemsByFile.get(docGroup.excelFile)!.push({
          sheetName: docGroup.sheetName,
          cellAddress: `${colToLetter(docGroup.excelCol)}${docGroup.excelRow}`,
          value: docNumStr,
          color: "#C6EFCE",
          docGroup,
        });
      }
    }
  }

  await Promise.allSettled(Array.from(itemsByFile.entries()).map(async ([fileName, items]) => {
    try {
      const res = await updateExcelCellsBatch(fileName, items.map((item) => ({ sheetName: item.sheetName, cellAddress: item.cellAddress, value: item.value, color: item.color })));
      if (res.success) {
        for (const item of items) item.docGroup.isFilled = true;
      } else {
        console.error(`Auto-sync fallo para ${fileName}:`, res.errors);
      }
    } catch (e) {
      console.error(`Auto-sync excepcion para ${fileName}:`, e);
    }
  }));

  return (
    <LiveReconciliationClient 
      initialBankList={bankList} 
      sapPayments={sapPayments} 
      vendorPayments={vendorPayments} 
    />
  );
}
