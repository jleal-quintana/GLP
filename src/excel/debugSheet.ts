import type { DebugEntry } from '../models/types';
import { brand } from '../branding/tokens';
import { safeFreezeRows, writeMatrix, writeRangeValues } from './sheetLayout';

export const DEBUG_SHEET_NAME = 'CapIV_Debug';

export function createDebugEntry(step: string, status: DebugEntry['status'], detail: string): DebugEntry {
  return {
    timestamp: new Date().toISOString(),
    step,
    status,
    detail,
  };
}

export async function appendDebug(entry: DebugEntry): Promise<void> {
  await appendDebugBatch([entry]);
}

export async function appendDebugBatch(entries: DebugEntry[]): Promise<void> {
  if (entries.length === 0) return;
  await Excel.run(async (context) => {
    const sheet = await ensureDebugSheet(context);
    const usedRange = sheet.getUsedRangeOrNullObject();
    usedRange.load('rowCount');
    await context.sync();

    const startRow = usedRange.isNullObject ? 1 : usedRange.rowCount;
    const rows = entries.map((entry) => [entry.timestamp, entry.step, entry.status, entry.detail]);
    const block = sheet.getRangeByIndexes(startRow, 0, rows.length, 4);
    writeRangeValues(block, rows, 'Filas debug');

    // Group contiguous rows with the same status to minimize formatting API calls.
    let runStart = 0;
    while (runStart < entries.length) {
      const status = entries[runStart].status;
      let runEnd = runStart + 1;
      while (runEnd < entries.length && entries[runEnd].status === status) runEnd++;
      formatStatusRow(sheet.getRangeByIndexes(startRow + runStart, 0, runEnd - runStart, 4), status);
      runStart = runEnd;
    }

    await context.sync();
  });
}

export class DebugBuffer {
  private entries: DebugEntry[] = [];

  push(step: string, status: DebugEntry['status'], detail: string): void {
    this.entries.push(createDebugEntry(step, status, detail));
  }

  async flush(): Promise<void> {
    if (this.entries.length === 0) return;
    const batch = this.entries;
    this.entries = [];
    try {
      await appendDebugBatch(batch);
    } catch {
      // Never let debug logging break the main workflow.
    }
  }
}

export async function ensureDebugSheet(context: Excel.RequestContext): Promise<Excel.Worksheet> {
  const sheets = context.workbook.worksheets;
  let sheet = sheets.getItemOrNullObject(DEBUG_SHEET_NAME);
  sheet.load('name');
  await context.sync();

  if (sheet.isNullObject) {
    sheet = sheets.add(DEBUG_SHEET_NAME);
    const header = sheet.getRange('A1:D1');
    writeMatrix(sheet, 'A1', [['Timestamp', 'Paso', 'Estado', 'Detalle']], 'Encabezado debug');
    header.format.fill.color = brand.forest;
    header.format.font.color = '#FFFFFF';
    header.format.font.bold = true;
    sheet.getRange('A:D').format.autofitColumns();
    await context.sync();
    await safeFreezeRows(context, sheet, 1, true);
  }

  sheet.visibility = Excel.SheetVisibility.visible;
  return sheet;
}

function formatStatusRow(range: Excel.Range, status: DebugEntry['status']): void {
  const colorByStatus: Record<DebugEntry['status'], string> = {
    info: '#FFFFFF',
    ok: '#EEF6E7',
    warning: '#FFF4D8',
    error: '#F8E1E1',
  };
  range.format.fill.color = colorByStatus[status];
}
