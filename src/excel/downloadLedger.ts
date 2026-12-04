import type { AreaWorkbookPlan, CapituloIvDownloadEvent, ProductionRecord } from '../models/types';
import { getOrAddSheet, safeFreezeRows, writeMatrix, writeRangeValues, writeTable, writeTitle } from './sheetLayout';

export const DOWNLOAD_LEDGER_SHEET = 'CapIV_Descarga';

export interface LedgerEntry {
  plan: AreaWorkbookPlan;
  event: Extract<CapituloIvDownloadEvent, { type: 'resource_completed' }>;
  timestamp: string;
}

export async function ensureDownloadLedger(plan: AreaWorkbookPlan): Promise<void> {
  await Excel.run(async (context) => {
    const sheet = await getOrAddSheet(context, DOWNLOAD_LEDGER_SHEET);
    const used = sheet.getUsedRangeOrNullObject();
    used.load('rowCount');
    await context.sync();

    if (used.isNullObject) {
      writeTitle(sheet, 'Descarga Capítulo IV', 'Resumen incremental por recurso descargado');
      const headers = ['Timestamp', 'Área', 'Nombre', 'Evento', 'Fuente', 'Año recurso', 'Filas leídas', 'Filas área', 'Petróleo', 'Gas', 'Agua', 'Agua iny.'];
      writeTable(sheet, 'A4:L4', headers, [], 'Descarga Capitulo IV');
      await context.sync();
      await safeFreezeRows(context, sheet, 4, true);
    }

    writeMatrix(sheet, 'A2', [[`Ultima area iniciada: ${plan.selection.areaId} - ${plan.selection.areaName}`]], 'Estado descarga');
    await context.sync();
  });
}

export async function appendDownloadLedgerEvent(plan: AreaWorkbookPlan, event: CapituloIvDownloadEvent): Promise<void> {
  if (event.type !== 'resource_completed') return;
  await appendDownloadLedgerBatch([{ plan, event, timestamp: new Date().toISOString() }]);
}

export async function appendDownloadLedgerBatch(entries: LedgerEntry[]): Promise<void> {
  if (entries.length === 0) return;

  await Excel.run(async (context) => {
    const sheet = await getOrAddSheet(context, DOWNLOAD_LEDGER_SHEET);
    const used = sheet.getUsedRangeOrNullObject();
    used.load('rowCount');
    await context.sync();

    let nextRow: number;
    if (used.isNullObject) {
      writeTitle(sheet, 'Descarga Capítulo IV', 'Resumen incremental por recurso descargado');
      const headers = ['Timestamp', 'Área', 'Nombre', 'Evento', 'Fuente', 'Año recurso', 'Filas leídas', 'Filas área', 'Petróleo', 'Gas', 'Agua', 'Agua iny.'];
      writeTable(sheet, 'A4:L4', headers, [], 'Descarga Capitulo IV');
      await context.sync();
      await safeFreezeRows(context, sheet, 4, true);
      nextRow = 4;
    } else {
      nextRow = used.rowCount;
    }

    const rows: (string | number)[][] = entries.map(({ plan, event, timestamp }) => {
      const totals = summarizeRecords(event.records);
      return [
        timestamp,
        plan.selection.areaId,
        plan.selection.areaName,
        'Recurso descargado',
        event.source,
        event.year ?? '',
        event.scannedRows,
        event.matchedRows,
        totals.oil,
        totals.gas,
        totals.water,
        totals.waterInjection,
      ];
    });

    writeRangeValues(sheet.getRangeByIndexes(nextRow, 0, rows.length, rows[0].length), rows, 'Filas descarga');
    const last = entries[entries.length - 1];
    writeMatrix(
      sheet,
      'A2',
      [[`Ultimo recurso: ${last.plan.selection.areaId} ${last.event.source} ${last.event.year ?? 'NC'} - ${last.event.matchedRows} coincidencias de ${last.event.scannedRows} filas`]],
      'Estado descarga',
    );
    await context.sync();
  });
}

function summarizeRecords(records: ProductionRecord[]): Pick<ProductionRecord, 'oil' | 'gas' | 'water' | 'waterInjection'> {
  return records.reduce(
    (total, record) => ({
      oil: total.oil + record.oil,
      gas: total.gas + record.gas,
      water: total.water + record.water,
      waterInjection: total.waterInjection + record.waterInjection,
    }),
    { oil: 0, gas: 0, water: 0, waterInjection: 0 },
  );
}
