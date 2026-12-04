import type {
  AreaWorkbookPlan,
  DataOutputTarget,
  MonthlyAggregate,
  OverwriteDecisionHandler,
  ProductionRecord,
  WorkbookAreaData,
} from '../models/types';
import { dataSheetName } from './names';
import { chunkRowsByByteLimit, withSuspendedCalculation } from './sheetLayout';

export interface DownloadedArea {
  plan: AreaWorkbookPlan;
  data: WorkbookAreaData;
  records: ProductionRecord[];
}

const EXCEL_MAX_ROWS = 1_048_576;
const EXCEL_MAX_COLUMNS = 16_384;
const AUTOFIT_SAMPLE_THRESHOLD = 2_000;
const AUTOFIT_SAMPLE_ROWS = 500;

export async function captureSelectedCell(granularity: DataOutputTarget['granularity']): Promise<DataOutputTarget> {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    range.load(['rowIndex', 'columnIndex']);
    sheet.load('name');
    await context.sync();
    const startAddress = `${excelColumn(range.columnIndex)}${range.rowIndex + 1}`;
    return {
      sheetName: sheet.name,
      startAddress,
      granularity,
      tableName: createTableName(sheet.name, startAddress),
    };
  });
}

export async function createNewDataSheetTarget(
  granularity: DataOutputTarget['granularity'],
  areas: Array<{ areaId: string; areaName: string }> = [],
): Promise<DataOutputTarget> {
  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load('items/name');
    await context.sync();
    const sheetName = nextAvailableDataSheetName(sheets.items.map((sheet) => sheet.name), areas);
    return {
      sheetName,
      startAddress: 'A1',
      granularity,
      tableName: createTableName(sheetName, 'A1'),
      createSheet: true,
    };
  });
}

export async function writeDatabaseTable(
  target: DataOutputTarget,
  downloads: DownloadedArea[],
  onOverwrite?: OverwriteDecisionHandler,
): Promise<{ rangeAddress: string; rowCount: number }> {
  const matrix = buildDatabaseMatrix(target.granularity, downloads);
  if (matrix.length > EXCEL_MAX_ROWS || matrix[0].length > EXCEL_MAX_COLUMNS) {
    throw new Error(
      `La tabla requiere ${matrix.length.toLocaleString('es-AR')} filas y ${matrix[0].length} columnas, `
      + 'y supera el límite de una hoja de Excel. Elegí menos áreas o un año de inicio más reciente.',
    );
  }
  const inspection = await inspectDestination(target, matrix.length, matrix[0].length);
  if (inspection.occupiedCells > 0 || inspection.overlappingTables.length > 0) {
    const accepted = onOverwrite ? await onOverwrite(inspection) : false;
    if (!accepted) throw new Error('La escritura fue cancelada para no sobrescribir datos existentes.');
  }

  await withSuspendedCalculation(async () => {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(target.sheetName);
      const start = sheet.getRange(target.startAddress);
      start.load(['rowIndex', 'columnIndex']);
      const sheetTables = sheet.tables;
      sheetTables.load('items/name');
      const workbookTables = context.workbook.tables;
      workbookTables.load('items/name');
      await context.sync();

      const tableRanges = sheetTables.items.map((table) => {
        const range = table.getRange();
        range.load(['rowIndex', 'columnIndex', 'rowCount', 'columnCount']);
        return { table, range, name: table.name };
      });
      await context.sync();

      const rowIndex = start.rowIndex;
      const columnIndex = start.columnIndex;
      const deletedTableNames = new Set<string>();
      for (const item of tableRanges) {
        if (rangesOverlap(rowIndex, columnIndex, matrix.length, matrix[0].length, item.range)) {
          deletedTableNames.add(item.name.toLowerCase());
          item.range.clear(Excel.ClearApplyTo.all);
          item.table.delete();
        }
      }

      const existingWorkbookTableNames = new Set(
        workbookTables.items
          .map((t) => t.name.toLowerCase())
          .filter((name) => !deletedTableNames.has(name)),
      );
      const uniqueTableName = ensureUniqueTableName(target.tableName, existingWorkbookTableNames);

      const output = sheet.getRangeByIndexes(rowIndex, columnIndex, matrix.length, matrix[0].length);
      output.clear(Excel.ClearApplyTo.all);
      await context.sync();

      // Byte-bounded chunks stay well below Excel Online's 5 MB request payload limit.
      const chunks = chunkRowsByByteLimit(matrix);
      let offset = 0;
      for (const values of chunks) {
        sheet.getRangeByIndexes(rowIndex + offset, columnIndex, values.length, matrix[0].length).values = values;
        await context.sync();
        offset += values.length;
      }

      const table = sheet.tables.add(output, true);
      table.name = uniqueTableName;
      table.showBandedRows = true;
      table.style = 'TableStyleMedium4';
      const header = table.getHeaderRowRange();
      header.format.fill.color = '#33492D';
      header.format.font.color = '#FFFFFF';
      header.format.font.bold = true;

      // Avoid full-table autofitRows/autofitColumns on large datasets which freezes Excel.
      if (matrix.length > AUTOFIT_SAMPLE_THRESHOLD) {
        sheet.getRangeByIndexes(rowIndex, columnIndex, AUTOFIT_SAMPLE_ROWS, matrix[0].length).format.autofitColumns();
      } else {
        output.format.autofitColumns();
      }

      sheet.activate();
      start.select();
      await context.sync();
    });
  });

  return {
    rangeAddress: inspection.rangeAddress,
    rowCount: matrix.length - 1,
  };
}

async function inspectDestination(target: DataOutputTarget, rowCount: number, columnCount: number) {
  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    let sheet = sheets.getItemOrNullObject(target.sheetName);
    sheet.load('isNullObject');
    await context.sync();
    if (sheet.isNullObject) {
      if (!target.createSheet) throw new Error(`La hoja ${target.sheetName} ya no existe. Elegí otro destino.`);
      sheet = sheets.add(target.sheetName);
    }
    const start = sheet.getRange(target.startAddress);
    start.load(['rowIndex', 'columnIndex']);
    const tables = sheet.tables;
    tables.load('items/name');
    await context.sync();
    if (start.rowIndex + rowCount > EXCEL_MAX_ROWS || start.columnIndex + columnCount > EXCEL_MAX_COLUMNS) {
      throw new Error(
        `La tabla no entra desde ${target.startAddress}. Elegí una celda más arriba o reducí la cantidad de datos.`,
      );
    }
    const destination = sheet.getRangeByIndexes(start.rowIndex, start.columnIndex, rowCount, columnCount);
    destination.load('address');
    const occupiedRange = destination.getUsedRangeOrNullObject(true);
    occupiedRange.load(['isNullObject', 'cellCount']);
    const tableRanges = tables.items.map((table) => {
      const range = table.getRange();
      range.load(['rowIndex', 'columnIndex', 'rowCount', 'columnCount']);
      return { name: table.name, range };
    });
    await context.sync();
    const occupiedCells = occupiedRange.isNullObject ? 0 : occupiedRange.cellCount;
    return {
      sheetName: target.sheetName,
      rangeAddress: destination.address,
      occupiedCells,
      overlappingTables: tableRanges
        .filter((item) => rangesOverlap(start.rowIndex, start.columnIndex, rowCount, columnCount, item.range))
        .map((item) => item.name),
    };
  });
}

export function buildDatabaseMatrix(granularity: DataOutputTarget['granularity'], downloads: DownloadedArea[]): (string | number)[][] {
  return granularity === 'area' ? areaMatrix(downloads) : wellMatrix(downloads);
}

function areaMatrix(downloads: DownloadedArea[]): (string | number)[][] {
  const headers = ['Fecha', 'Año', 'Mes', 'Código área', 'Área', 'Provincia', 'Petróleo', 'Gas', 'Agua', 'Bruta', 'Agua inyectada', 'Gas inyectado', 'Pozos petróleo', 'Pozos gas', 'Inyectores', 'Inyectores gas'];
  const rows = downloads.flatMap(({ plan, data }) => data.monthly.map((month) => areaRow(plan, month)));
  return [headers, ...rows];
}

function areaRow(plan: AreaWorkbookPlan, month: MonthlyAggregate): (string | number)[] {
  return [
    month.date,
    month.year,
    month.month,
    plan.selection.areaId,
    plan.selection.areaName,
    plan.selection.province,
    month.oil,
    month.gas,
    month.water,
    month.gross,
    month.waterInjection,
    month.gasInjection,
    month.oilWells,
    month.gasWells,
    month.injectorWells,
    month.gasInjectorWells,
  ];
}

function wellMatrix(downloads: DownloadedArea[]): (string | number)[][] {
  const headers = ['Año', 'Mes', 'Código área', 'Área', 'Provincia', 'ID pozo', 'Pozo', 'Petróleo', 'Gas', 'Agua', 'Agua inyectada', 'Gas inyectado'];
  const rows = downloads.flatMap(({ plan, records }) => records.map((record) => [
    record.year,
    record.month,
    record.areaId,
    record.areaName,
    plan.selection.province,
    record.wellId,
    record.wellName,
    record.oil,
    record.gas,
    record.water,
    record.waterInjection,
    record.gasInjection,
  ]));
  return [headers, ...rows];
}

function createTableName(sheetName: string, address: string): string {
  const suffix = `${sheetName}_${address}`.replace(/[^A-Za-z0-9_]/g, '_').slice(0, 180);
  return `CapIV_Datos_${suffix}`;
}

export function ensureUniqueTableName(desired: string, existingLowercase: Set<string>): string {
  const base = desired.replace(/[^A-Za-z0-9_]/g, '_').slice(0, 200) || 'CapIV_Datos';
  if (!existingLowercase.has(base.toLowerCase())) return base;
  let suffix = 2;
  while (existingLowercase.has(`${base}_${suffix}`.toLowerCase())) suffix++;
  return `${base}_${suffix}`;
}

export function rangesOverlap(
  rowIndex: number,
  columnIndex: number,
  rowCount: number,
  columnCount: number,
  other: { rowIndex: number; columnIndex: number; rowCount: number; columnCount: number },
): boolean {
  return !(
    rowIndex + rowCount <= other.rowIndex ||
    other.rowIndex + other.rowCount <= rowIndex ||
    columnIndex + columnCount <= other.columnIndex ||
    other.columnIndex + other.columnCount <= columnIndex
  );
}

export function nextAvailableDataSheetName(
  existingNames: string[],
  areas: Array<{ areaId: string; areaName: string }> = [],
): string {
  return dataSheetName(areas, existingNames);
}

function excelColumn(index: number): string {
  let value = index + 1;
  let output = '';
  while (value > 0) {
    value--;
    output = String.fromCharCode(65 + (value % 26)) + output;
    value = Math.floor(value / 26);
  }
  return output;
}
