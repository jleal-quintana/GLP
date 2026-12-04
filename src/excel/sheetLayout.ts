import { brand } from '../branding/tokens';

const TABLE_WRITE_BATCH_ROWS = 5000;
const DEFAULT_CHUNK_MAX_BYTES = 1_800_000;
const DEFAULT_CHUNK_MAX_ROWS = 10_000;
const AUTOFIT_SAMPLE_THRESHOLD = 2000;
const AUTOFIT_SAMPLE_ROWS = 500;

export function chunkRowsByByteLimit<T>(
  rows: T[],
  maxBytes = DEFAULT_CHUNK_MAX_BYTES,
  maxRows = DEFAULT_CHUNK_MAX_ROWS,
): T[][] {
  if (rows.length === 0) return [];
  const chunks: T[][] = [];
  let current: T[] = [];
  let currentBytes = 2;

  for (const row of rows) {
    const estimatedBytes = estimateRowBytes(row);
    if (current.length > 0 && (current.length >= maxRows || currentBytes + estimatedBytes > maxBytes)) {
      chunks.push(current);
      current = [];
      currentBytes = 2;
    }
    current.push(row);
    currentBytes += estimatedBytes;
  }
  if (current.length > 0) chunks.push(current);
  return chunks;
}

function estimateRowBytes(row: unknown): number {
  if (!Array.isArray(row)) return 64;
  let bytes = 4;
  for (const cell of row) {
    if (typeof cell === 'string') bytes += cell.length * 2 + 4;
    else if (typeof cell === 'number') bytes += 16;
    else bytes += 8;
  }
  return bytes;
}

export async function withSuspendedCalculation<T>(work: () => Promise<T>): Promise<T> {
  if (typeof Excel === 'undefined') return work();
  let previousMode: Excel.CalculationMode | string | undefined;
  let switchedToManual = false;
  try {
    await Excel.run(async (context) => {
      const app = context.workbook.application;
      app.load('calculationMode');
      await context.sync();
      previousMode = app.calculationMode;
      if (previousMode !== Excel.CalculationMode.manual) {
        app.calculationMode = Excel.CalculationMode.manual;
        switchedToManual = true;
        await context.sync();
      }
    });
  } catch {
    // Older hosts or restricted workbooks may not expose calculationMode; continue normally.
  }

  try {
    return await work();
  } finally {
    if (switchedToManual) {
      try {
        await Excel.run(async (context) => {
          const app = context.workbook.application;
          app.calculationMode = (previousMode as Excel.CalculationMode) || Excel.CalculationMode.automatic;
          app.calculate(Excel.CalculationType.full);
          await context.sync();
        });
      } catch {
        // Best-effort restore.
      }
    }
  }
}

/**
 * Freezes rows on a worksheet safely. Callers must sync required writes BEFORE
 * calling this helper so cosmetic freeze errors never swallow real write failures.
 */
export async function safeFreezeRows(
  context: Excel.RequestContext,
  sheet: Excel.Worksheet,
  rows: number,
  restoreActiveSheet = false,
): Promise<void> {
  try {
    let previousSheetName: string | undefined;
    if (restoreActiveSheet) {
      const active = context.workbook.worksheets.getActiveWorksheet();
      active.load('name');
      sheet.load('name');
      await context.sync();
      if (active.name !== sheet.name) {
        previousSheetName = active.name;
      }
    }
    sheet.activate();
    sheet.freezePanes.freezeRows(rows);
    if (previousSheetName) {
      context.workbook.worksheets.getItem(previousSheetName).activate();
    }
    await context.sync();
  } catch {
    // freezeRows is purely cosmetic and can throw GeneralException in some Excel states.
  }
}

export async function getOrAddSheet(context: Excel.RequestContext, name: string): Promise<Excel.Worksheet> {
  let sheet = context.workbook.worksheets.getItemOrNullObject(name);
  sheet.load('name');
  await context.sync();
  if (sheet.isNullObject) sheet = context.workbook.worksheets.add(name);
  sheet.visibility = Excel.SheetVisibility.visible;
  return sheet;
}

export function writeTitle(sheet: Excel.Worksheet, title: string, subtitle: string): void {
  writeMatrix(sheet, 'A1', [[title]], 'Titulo');
  sheet.getRange('A1').format.font.bold = true;
  sheet.getRange('A1').format.font.size = 16;
  sheet.getRange('A1').format.font.color = brand.olive;
  writeMatrix(sheet, 'A2', [[subtitle]], 'Subtitulo');
  sheet.getRange('A2').format.font.color = brand.muted;
}

export function writeMatrix(sheet: Excel.Worksheet, startAddress: string, values: (string | number)[][], label: string): Excel.Range {
  validateMatrix(label, values);
  const width = values[0]?.length ?? 0;
  const height = values.length;
  if (width === 0 || height === 0) {
    throw new Error(`${label} ${startAddress}: matriz vacia`);
  }
  const range = sheet.getRange(startAddress).getCell(0, 0).getResizedRange(height - 1, width - 1);
  range.values = values;
  return range;
}

export function writeTable(sheet: Excel.Worksheet, headerAddress: string, headers: string[], rows: (string | number)[][], label: string): void {
  validateRows(label, headers, rows);
  const header = writeMatrix(sheet, headerAddress, [headers], `${label} encabezado`);
  header.format.fill.color = brand.olive;
  header.format.font.color = '#FFFFFF';
  header.format.font.bold = true;

  if (rows.length > 0) {
    for (let offset = 0; offset < rows.length; offset += TABLE_WRITE_BATCH_ROWS) {
      const batch = rows.slice(offset, offset + TABLE_WRITE_BATCH_ROWS);
      const body = header.getCell(0, 0).getOffsetRange(1 + offset, 0).getResizedRange(batch.length - 1, headers.length - 1);
      writeRangeValues(body, batch, `${label} filas ${offset + 1}-${offset + batch.length}`);
    }
  }

  if (rows.length > AUTOFIT_SAMPLE_THRESHOLD) {
    header.getCell(0, 0).getResizedRange(AUTOFIT_SAMPLE_ROWS, headers.length - 1).format.autofitColumns();
  } else {
    header.worksheet.getUsedRangeOrNullObject().format.autofitColumns();
  }
}

export async function writeTableChunked(
  context: Excel.RequestContext,
  sheet: Excel.Worksheet,
  headerAddress: string,
  headers: string[],
  rows: (string | number)[][],
  label: string,
): Promise<void> {
  validateRows(label, headers, rows);
  const header = writeMatrix(sheet, headerAddress, [headers], `${label} encabezado`);
  header.format.fill.color = brand.olive;
  header.format.font.color = '#FFFFFF';
  header.format.font.bold = true;
  await context.sync();

  const chunks = chunkRowsByByteLimit(rows);
  let offset = 0;
  for (const chunk of chunks) {
    const body = header.getCell(0, 0).getOffsetRange(1 + offset, 0).getResizedRange(chunk.length - 1, headers.length - 1);
    writeRangeValues(body, chunk, `${label} filas ${offset + 1}-${offset + chunk.length}`);
    await context.sync();
    offset += chunk.length;
  }

  if (rows.length > AUTOFIT_SAMPLE_THRESHOLD) {
    header.getCell(0, 0).getResizedRange(AUTOFIT_SAMPLE_ROWS, headers.length - 1).format.autofitColumns();
  } else {
    header.worksheet.getUsedRangeOrNullObject().format.autofitColumns();
  }
}

export function writeRangeValues(range: Excel.Range, values: (string | number)[][], label: string): void {
  validateMatrix(label, values);
  range.values = values;
}

export function addLineChart(
  sheet: Excel.Worksheet,
  source: Excel.Range,
  title: string,
  topLeft: string,
  bottomRight: string,
  yAxisTitle?: string,
  color = brand.olive,
): void {
  const chart = sheet.charts.add(Excel.ChartType.line, source, Excel.ChartSeriesBy.columns);
  chart.title.text = title;
  chart.title.format.font.name = 'Montserrat';
  chart.title.format.font.size = 12;
  chart.title.format.font.bold = true;
  chart.title.format.font.color = brand.forest;
  chart.legend.position = Excel.ChartLegendPosition.bottom;
  chart.legend.visible = false;
  chart.plotVisibleOnly = false;
  chart.displayBlanksAs = Excel.ChartDisplayBlanksAs.notPlotted;
  chart.format.fill.setSolidColor('#FFFFFF');
  chart.plotArea.format.fill.setSolidColor('#FFFFFF');
  chart.axes.categoryAxis.title.text = 'Mes';
  chart.axes.categoryAxis.title.visible = true;
  chart.axes.valueAxis.minimum = 0;
  chart.axes.valueAxis.numberFormat = '#,##0';
  chart.axes.valueAxis.majorGridlines.format.line.color = brand.slate;
  if (yAxisTitle) {
    chart.axes.valueAxis.title.text = yAxisTitle;
    chart.axes.valueAxis.title.visible = true;
  }
  const series = chart.series.getItemAt(0);
  series.markerStyle = Excel.ChartMarkerStyle.none;
  series.format.line.color = color;
  series.format.line.weight = 2;
  chart.setPosition(topLeft, bottomRight);
}

function validateRows(label: string, headers: string[], rows: (string | number)[][]): void {
  for (let index = 0; index < rows.length; index++) {
    if (rows[index].length !== headers.length) {
      throw new Error(
        `${label}: fila ${index + 1} tiene ${rows[index].length} columnas; se esperaban ${headers.length}`,
      );
    }
  }
}

function validateMatrix(label: string, values: (string | number)[][]): void {
  if (values.length === 0) return;
  const width = values[0].length;
  for (let index = 0; index < values.length; index++) {
    if (values[index].length !== width) {
      throw new Error(`${label}: fila ${index + 1} tiene ${values[index].length} columnas; se esperaban ${width}`);
    }
  }
}
