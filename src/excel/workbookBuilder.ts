import type {
  AreaForecastOverrideField,
  AreaWorkbookPlan,
  AssetGroup,
  BuildProgressHandler,
  DataOutputTarget,
  MissingMonthsDecisionHandler,
  MonthlyAggregate,
  OverwriteDecisionHandler,
  ProductionRecord,
  WorkbookAreaData,
} from '../models/types';
import { normalizeAssetGroups } from '../domain/assets';
import { addMonths, evaluateForecast, lastNonMissing, resolveAreaParams } from '../domain/forecast';
import { aggregateMonthly, countProductionResources, fetchAreasProduction } from '../services/capiv';
import { CapivError } from '../services/errors';
import { throwIfCancelled } from '../services/http';
import { writeAreaForecastSheets } from './areaSheets';
import { writeDatabaseTable } from './databaseSheet';
import { DebugBuffer } from './debugSheet';
import { appendDownloadLedgerBatch, type LedgerEntry } from './downloadLedger';
import { areaSheetNames, assetSheetName, STATE_SHEET, SUMMARY_SHEET } from './names';
import { addLineChart, getOrAddSheet, safeFreezeRows, withSuspendedCalculation, writeMatrix, writeTable, writeTitle } from './sheetLayout';
import { readSavedWorkbookPlans } from './workbookState';

interface BuildResult extends WorkbookAreaData {
  summary: SummaryMonthly[];
  pronoRowCount: number;
}

interface SummaryMonthly {
  date: string;
  oil: number;
  gas: number;
  water: number;
  gross: number;
  kind: 'hist' | 'prono';
}

export interface BuildForecastOptions {
  assetGroups?: AssetGroup[];
  applyOverrideFields?: Record<string, AreaForecastOverrideField[]>;
}

export async function downloadWorkbookData(
  plans: AreaWorkbookPlan[],
  outputOrFactory: DataOutputTarget | (() => Promise<DataOutputTarget>),
  onProgress?: BuildProgressHandler,
  onMissingMonths?: MissingMonthsDecisionHandler,
  onOverwrite?: OverwriteDecisionHandler,
  signal?: AbortSignal,
  onPhaseChange?: (phase: 'downloading' | 'writing') => void,
): Promise<DataOutputTarget> {
  const debug = new DebugBuffer();
  const ledgerEntries: LedgerEntry[] = [];
  const saved = await readSavedWorkbookPlans();
  const total = estimateWorkUnits(plans);
  let completed = 0;
  const planByAreaId = new Map(plans.map((plan, idx) => [plan.selection.areaId, { plan, areaIndex: idx + 1 }]));

  const report = (message: string, plan?: AreaWorkbookPlan, areaIndex?: number, increment = 0) => {
    completed = Math.min(total, completed + increment);
    onProgress?.({
      areaId: plan?.selection.areaId,
      areaIndex,
      areaTotal: plans.length,
      completed,
      total,
      percent: total ? Math.round((completed / total) * 100) : 0,
      message,
    });
  };

  const startedAt = Date.now();
  onPhaseChange?.('downloading');
  report(`Descargando ${plans.length} ${plans.length === 1 ? 'área' : 'áreas'} en paralelo…`);
  debug.push('Inicio', 'info', `Áreas seleccionadas (${plans.length}): ${plans.map((p) => p.selection.areaId).join(', ')}`);

  try {
    throwIfCancelled(signal);
    const requests = plans.map((plan) => ({
      area: plan.selection,
      startYear: plan.override?.startYear ?? plan.selection.startYearOverride ?? plan.defaults.startYear,
    }));

    const recordsByArea = await fetchAreasProduction(requests, {
      signal,
      onStep: (areaId, message, completedYear) => {
        const entry = planByAreaId.get(areaId);
        report(message, entry?.plan, entry?.areaIndex, completedYear ? 1 : 0);
        debug.push(areaId, 'info', message);
      },
      onEvent: (areaId, event) => {
        if (event.type !== 'resource_completed') return;
        const entry = planByAreaId.get(areaId);
        if (entry) {
          ledgerEntries.push({ plan: entry.plan, event, timestamp: new Date().toISOString() });
        }
      },
    });

    throwIfCancelled(signal);
    const downloadSecs = ((Date.now() - startedAt) / 1000).toFixed(1);
    debug.push('Descarga', 'ok', `Descarga completa en ${downloadSecs} s`);

    const results: Array<{ plan: AreaWorkbookPlan; data: WorkbookAreaData; records: ProductionRecord[] }> = [];
    for (const [index, plan] of plans.entries()) {
      throwIfCancelled(signal);
      const areaIndex = index + 1;
      const startYear = plan.override?.startYear ?? plan.selection.startYearOverride ?? plan.defaults.startYear;
      const records = recordsByArea.get(plan.selection.areaId) ?? [];
      if (records.length === 0) {
        throw new CapivError({
          origin: 'data',
          title: `Sin registros publicados para ${plan.selection.areaId}`,
          detail: `Capítulo IV no tiene registros de producción para ${plan.selection.areaName} (${plan.selection.areaId}) desde ${startYear}. Probá con un año de inicio anterior o revisá otra área.`,
          technical: `0 records for ${plan.selection.areaId} >= ${startYear}`,
          retryable: false,
        });
      }

      report(`Armando serie mensual ${plan.selection.areaId}: ${records.length.toLocaleString('es-AR')} pozo-mes`, plan, areaIndex, 2);
      debug.push(plan.selection.areaId, 'ok', `Registros pozo-mes descargados: ${records.length}`);

      const monthly = aggregateMonthly(records, startYear);
      debug.push(plan.selection.areaId, 'ok', `Serie mensual armada: ${monthly.length} meses`);

      const middleWarnings = monthly
        .filter((m) => m.missingKind === 'middle')
        .map((m) => `${m.year}-${String(m.month).padStart(2, '0')}`);
      const leadingMissing = monthly.filter((m) => m.missingKind === 'leading').length;
      let middleMissingPolicy: 'blank' | 'zero' = 'blank';
      if (middleWarnings.length > 0) {
        debug.push(plan.selection.areaId, 'warning', `Se pide decisión por faltantes intermedios: ${middleWarnings.join(', ')}`);
        report(`Esperando decisión por faltantes en ${plan.selection.areaId}`, plan, areaIndex);
        middleMissingPolicy = onMissingMonths
          ? await onMissingMonths({
              areaId: plan.selection.areaId,
              areaName: plan.selection.areaName,
              months: middleWarnings,
            })
          : 'blank';
        throwIfCancelled(signal);
        debug.push(plan.selection.areaId, 'info', `Decisión faltantes intermedios: ${middleMissingPolicy}`);
      }
      if (leadingMissing > 0) {
        debug.push(plan.selection.areaId, 'info', `${leadingMissing} meses iniciales sin dato completados con 0`);
      }
      if (middleWarnings.length > 0) {
        debug.push(plan.selection.areaId, 'warning', `Meses intermedios faltantes: ${middleWarnings.join(', ')}. Política: ${middleMissingPolicy}`);
      }
      report(`Preparando base ${plan.selection.areaId}`, plan, areaIndex, 1);
      results.push({
        plan,
        data: {
          areaId: plan.selection.areaId,
          areaName: plan.selection.areaName,
          monthly,
          warnings: middleWarnings,
          middleMissingPolicy,
        },
        records,
      });
    }

    throwIfCancelled(signal);
    onPhaseChange?.('writing');
    const output = typeof outputOrFactory === 'function' ? await outputOrFactory() : outputOrFactory;

    report('Escribiendo tabla en Excel…', undefined, undefined, 1);
    const written = await writeDatabaseTable(output, results, onOverwrite);
    debug.push('Base de datos', 'ok', `${written.rowCount} filas escritas en ${written.rangeAddress}`);

    if (ledgerEntries.length > 0) {
      try {
        await appendDownloadLedgerBatch(ledgerEntries);
      } catch (ledgerError) {
        const detail = ledgerError instanceof Error ? ledgerError.message : String(ledgerError);
        debug.push('CapIV_Descarga', 'warning', `No se pudo escribir trazabilidad de descarga: ${detail}`);
      }
    }

    report('Guardando estado del libro…', undefined, undefined, 1);
    const mergedPlans = mergePlans(saved?.plans ?? [], plans);
    const mergedData = mergeData(saved?.data ?? [], results.map((result) => result.data));
    await writeState(mergedPlans, mergedData, {
      dataSavedAt: new Date().toISOString(),
      forecastSavedAt: saved?.forecastSavedAt,
    }, output, saved?.assetGroups);
    debug.push(STATE_SHEET, 'ok', 'Estado guardado');

    const totalSecs = ((Date.now() - startedAt) / 1000).toFixed(1);
    report(`Datos actualizados en ${totalSecs} s`, undefined, undefined, total - completed);
    debug.push('Fin datos', 'ok', `Descarga y escritura completadas en ${totalSecs} s`);
    return output;
  } catch (error) {
    const detail = error instanceof Error ? error.stack ?? error.message : String(error);
    debug.push('Descarga', 'error', detail);
    throw error;
  } finally {
    await debug.flush();
  }
}

export async function buildForecastWorkbook(
  plans: AreaWorkbookPlan[],
  onProgress?: BuildProgressHandler,
  options: BuildForecastOptions = {},
): Promise<void> {
  const saved = await readSavedWorkbookPlans();
  if (!saved || saved.data.length === 0) {
    throw new CapivError({
      origin: 'data',
      title: 'No hay datos descargados en este libro',
      detail: 'Completá primero el flujo Datos antes de generar pronósticos.',
      technical: 'Empty _CapIV_State',
      retryable: false,
    });
  }

  const debug = new DebugBuffer();
  const total = plans.length * 3 + 2;
  let completed = 0;
  const report = (message: string, plan?: AreaWorkbookPlan, areaIndex?: number, increment = 0) => {
    completed = Math.min(total, completed + increment);
    onProgress?.({
      areaId: plan?.selection.areaId,
      areaIndex,
      areaTotal: plans.length,
      completed,
      total,
      percent: total ? Math.round((completed / total) * 100) : 0,
      message,
    });
  };

  const startedAt = Date.now();
  report('Leyendo datos del libro');
  debug.push('Inicio pronósticos', 'info', `Áreas: ${plans.map((plan) => plan.selection.areaId).join(', ')}`);

  try {
    await withSuspendedCalculation(async () => {
      const results: BuildResult[] = [];
      for (const [index, plan] of plans.entries()) {
        const areaIndex = index + 1;
        const data = saved.data.find((item) => item.areaId === plan.selection.areaId);
        if (!data) throw new Error(`No hay datos descargados para ${plan.selection.areaId}.`);

        report(`Preparando pronóstico ${plan.selection.areaId}`, plan, areaIndex, 1);
        const summary = buildAreaSummary(plan, data.monthly, data.middleMissingPolicy);
        const pronoRowCount = data.monthly.length + (data.monthly.length > 0 ? plan.defaults.horizonYears * 12 : 0);
        await writeAreaForecastSheets(
          plan,
          data.monthly,
          data.middleMissingPolicy,
          options.applyOverrideFields?.[plan.selection.areaId],
          debug,
        );
        report(`Pronóstico escrito ${plan.selection.areaId}`, plan, areaIndex, 1);
        results.push({ ...data, summary, pronoRowCount });
        debug.push(plan.selection.areaId, 'ok', `Pronóstico generado: ${summary.length} meses`);
        report(`Área ${plan.selection.areaId} completada`, plan, areaIndex, 1);
      }

      report('Escribiendo resumen consolidado', undefined, undefined, 1);
      await loggedStep(debug, 'Resumen consolidado', () => writeSummary(results, debug));
      const assetGroups = normalizeAssetGroups(options.assetGroups ?? saved.assetGroups, results.map((result) => result.areaId));
      await loggedStep(debug, 'Resumen de activos', () => writeAssetSummaries(results, saved.assetGroups, assetGroups, debug));
      const forecastSavedAt = new Date().toISOString();
      await loggedStep(debug, 'Estado del libro', () => writeState(
        mergePlans(saved.plans, plans),
        saved.data,
        { dataSavedAt: saved.dataSavedAt, forecastSavedAt },
        saved.dataOutput,
        assetGroups,
      ));
    });

    await Excel.run(async (context) => {
      context.workbook.worksheets.getItem(SUMMARY_SHEET).activate();
      await context.sync();
    }).catch(() => undefined);

    const totalSecs = ((Date.now() - startedAt) / 1000).toFixed(1);
    report(`Pronósticos actualizados en ${totalSecs} s`, undefined, undefined, total - completed);
    debug.push('Fin pronósticos', 'ok', `Pronósticos y resumen actualizados en ${totalSecs} s`);
  } catch (error) {
    const detail = error instanceof Error ? error.stack ?? error.message : String(error);
    debug.push('Pronósticos', 'error', detail);
    throw error;
  } finally {
    await debug.flush();
  }
}

export async function buildWorkbook(
  plans: AreaWorkbookPlan[],
  output: DataOutputTarget,
  onProgress?: BuildProgressHandler,
  onMissingMonths?: MissingMonthsDecisionHandler,
): Promise<void> {
  await downloadWorkbookData(plans, output, onProgress, onMissingMonths);
  await buildForecastWorkbook(plans, onProgress);
}

function estimateWorkUnits(plans: AreaWorkbookPlan[]): number {
  const perAreaFixedSteps = 3;
  const globalSteps = 2;
  return plans.reduce((total, plan) => {
    const startYear = plan.override?.startYear ?? plan.selection.startYearOverride ?? plan.defaults.startYear;
    return total + countProductionResources(startYear) + perAreaFixedSteps;
  }, globalSteps);
}

async function loggedStep(debug: DebugBuffer, step: string, action: () => Promise<void>): Promise<void> {
  debug.push(step, 'info', `Escribiendo ${step}`);
  try {
    await action();
    debug.push(step, 'ok', `${step} listo`);
  } catch (error) {
    const detail = error instanceof Error ? error.message : String(error);
    debug.push(step, 'error', `Fallo ${step}: ${detail}`);
    throw error;
  }
}

function mergePlans(existing: AreaWorkbookPlan[], replacements: AreaWorkbookPlan[]): AreaWorkbookPlan[] {
  const byArea = new Map(existing.map((plan) => [plan.selection.areaId, plan]));
  for (const plan of replacements) byArea.set(plan.selection.areaId, plan);
  return [...byArea.values()];
}

function mergeData(existing: WorkbookAreaData[], replacements: WorkbookAreaData[]): WorkbookAreaData[] {
  const byArea = new Map(existing.map((data) => [data.areaId, data]));
  for (const data of replacements) byArea.set(data.areaId, data);
  return [...byArea.values()];
}

async function writeSummary(results: BuildResult[], debug: DebugBuffer): Promise<void> {
  await writeSummarySheet(
    SUMMARY_SHEET,
    'Resumen consolidado de áreas',
    'Suma de históricos y proyecciones individuales',
    results,
    'Resumen Areas',
    debug,
  );
}

async function writeAssetSummaries(
  results: BuildResult[],
  previousGroups: AssetGroup[],
  groups: AssetGroup[],
  debug: DebugBuffer,
): Promise<void> {
  const activeNames = new Set(groups.map((group) => assetSheetName(group.name)));
  await Excel.run(async (context) => {
    const toCheck = previousGroups
      .map((group) => assetSheetName(group.name))
      .filter((name) => !activeNames.has(name))
      .map((name) => {
        const sheet = context.workbook.worksheets.getItemOrNullObject(name);
        sheet.load('isNullObject');
        return sheet;
      });
    if (toCheck.length > 0) {
      await context.sync();
      for (const sheet of toCheck) {
        if (!sheet.isNullObject) sheet.delete();
      }
      await context.sync();
    }
  });
  for (const group of groups) {
    const included = results.filter((result) => group.areaIds.includes(result.areaId));
    if (included.length === 0) continue;
    try {
      await writeSummarySheet(
        assetSheetName(group.name),
        `Resumen de activo - ${group.name}`,
        `Suma de ${included.length} ${included.length === 1 ? 'concesión' : 'concesiones'} pronosticadas por separado`,
        included,
        `Activo ${group.name}`,
        debug,
        group.name,
      );
    } catch (error) {
      const detail = error instanceof Error ? error.message : String(error);
      throw new Error(`Activo ${group.name}: ${detail}`);
    }
  }
}

async function writeSummarySheet(
  sheetName: string,
  title: string,
  subtitle: string,
  results: BuildResult[],
  tableLabel: string,
  debug: DebugBuffer,
  chartPrefix?: string,
): Promise<void> {
  const softWarnings: string[] = [];
  await Excel.run(async (context) => {
    const checkpoint = async (label: string) => {
      try {
        await context.sync();
      } catch (error) {
        const detail = error instanceof Error ? error.message : String(error);
        throw new Error(`${label}: ${detail}`);
      }
    };
    const softCheckpoint = async (label: string) => {
      try {
        await context.sync();
      } catch (error) {
        const detail = error instanceof Error ? error.message : String(error);
        softWarnings.push(`${label}: ${detail}`);
      }
    };
    const sheet = await getOrAddSheet(context, sheetName);
    const charts = sheet.charts;
    charts.load('items');
    await context.sync();
    for (const chart of charts.items) chart.delete();
    sheet.getRange().clear();
    await checkpoint('Preparación de hoja');
    writeTitle(sheet, title, subtitle);
    const headers = ['Área', 'Nombre', 'Último mes', 'Petróleo último', 'Gas último', 'Bruta última', 'Advertencias'];
    const rows = results.map((result) => {
      const last = result.monthly.at(-1);
      return [
        result.areaId,
        result.areaName,
        last?.date ?? 'Sin datos',
        last?.oil ?? 0,
        last?.gas ?? 0,
        last?.gross ?? 0,
        result.warnings.join(', '),
      ];
    });
    writeTable(sheet, 'A4:G4', headers, rows, tableLabel);
    await checkpoint('Tabla de áreas');
    await writeConsolidatedMonthly(sheet, results, checkpoint, softCheckpoint, chartPrefix);
    await safeFreezeRows(context, sheet, 14);
  });
  for (const warning of softWarnings) {
    debug.push(sheetName, 'warning', warning);
  }
}

async function writeState(
  plans: AreaWorkbookPlan[],
  results: WorkbookAreaData[],
  timestamps: { dataSavedAt?: string; forecastSavedAt?: string },
  dataOutput?: DataOutputTarget,
  assetGroups: AssetGroup[] = [],
): Promise<void> {
  await Excel.run(async (context) => {
    const sheet = await getOrAddSheet(context, STATE_SHEET);
    sheet.visibility = Excel.SheetVisibility.veryHidden;
    sheet.getRange().clear();
    writeWorkbookState(sheet, { schema: 4, plans, results, savedAt: new Date().toISOString(), ...timestamps, dataOutput, assetGroups });
    await context.sync();
  });
}

function writeWorkbookState(sheet: Excel.Worksheet, state: unknown): void {
  const serialized = JSON.stringify(state);
  const chunkSize = 30000;
  const rows: string[][] = [];
  for (let index = 0; index < serialized.length; index += chunkSize) {
    rows.push([serialized.slice(index, index + chunkSize)]);
  }
  writeMatrix(sheet, 'A1', rows.length ? rows : [['']], 'Estado workbook');
}

async function writeConsolidatedMonthly(
  sheet: Excel.Worksheet,
  results: BuildResult[],
  checkpoint: (label: string) => Promise<void>,
  softCheckpoint: (label: string) => Promise<void>,
  chartPrefix?: string,
): Promise<void> {
  const byDate = new Map<string, { oil: number; gas: number; water: number; gross: number; kind: 'hist' | 'prono' }>();
  for (const result of results) {
    for (const month of result.summary) {
      const current = byDate.get(month.date) ?? { oil: 0, gas: 0, water: 0, gross: 0, kind: month.kind };
      current.oil += month.oil;
      current.gas += month.gas;
      current.water += month.water;
      current.gross += month.gross;
      if (month.kind === 'prono') current.kind = 'prono';
      byDate.set(month.date, current);
    }
  }
  const rows = [...byDate.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([date, values], index) => {
      const summaryRow = 15 + index;
      return [
        date,
        values.kind,
        consolidatedFormula(results, summaryRow, [1, 2]),
        consolidatedFormula(results, summaryRow, [3, 4]),
        consolidatedFormula(results, summaryRow, [7, 8]),
        consolidatedFormula(results, summaryRow, [5, 6]),
      ];
    });
  writeTable(sheet, 'A14:F14', ['Fecha', 'Tipo', 'Petróleo total', 'Gas total', 'Agua total', 'Bruta total'], rows, 'Resumen mensual');
  await checkpoint('Tabla mensual consolidada');
  const oilSource = writeSummaryChartSource(sheet, 25, rows.length, 'C', 'Petróleo total');
  const gasSource = writeSummaryChartSource(sheet, 28, rows.length, 'D', 'Gas total');
  const waterSource = writeSummaryChartSource(sheet, 31, rows.length, 'E', 'Agua total');
  const grossSource = writeSummaryChartSource(sheet, 34, rows.length, 'F', 'Bruta total');
  await checkpoint('Fuentes de gráficos');
  const prefix = chartPrefix ? `${chartPrefix} - ` : '';
  addLineChart(sheet, oilSource, `${prefix}Petróleo`, 'I4', 'P22', 'm³/mes');
  await checkpoint('Gráfico Petróleo');
  addLineChart(sheet, gasSource, `${prefix}Gas`, 'Q4', 'X22', 'miles de m³/mes', '#1B4B6C');
  await checkpoint('Gráfico Gas');
  addLineChart(sheet, waterSource, `${prefix}Agua`, 'I24', 'P42', 'm³/mes', '#1B4B6C');
  await checkpoint('Gráfico Agua');
  addLineChart(sheet, grossSource, `${prefix}Producción bruta`, 'Q24', 'X42', 'm³/mes');
  await checkpoint('Gráfico Producción bruta');
  sheet.getRangeByIndexes(0, 25, Math.max(15 + rows.length, 16), 11).columnHidden = true;
  await softCheckpoint('Ocultar columnas auxiliares');
}

function writeSummaryChartSource(
  sheet: Excel.Worksheet,
  startColumn: number,
  rowCount: number,
  valueColumn: string,
  valueHeader: string,
): Excel.Range {
  const header = sheet.getRangeByIndexes(13, startColumn, 1, 2);
  header.values = [['Fecha', valueHeader]];
  header.format.fill.color = '#DAE0E5';
  header.format.font.bold = true;
  if (rowCount > 0) {
    const formulas = Array.from({ length: rowCount }, (_, index) => {
      const sourceRow = 15 + index;
      return [`=$A$${sourceRow}`, `=$${valueColumn}$${sourceRow}`];
    });
    sheet.getRangeByIndexes(14, startColumn, rowCount, 2).formulas = formulas;
  }
  return sheet.getRangeByIndexes(13, startColumn, rowCount + 1, 2);
}

export function consolidatedFormula(
  results: Array<{ areaId: string; pronoRowCount: number }>,
  summaryRow: number,
  valueColumns: number[],
): string {
  const terms: string[] = [];
  for (const result of results) {
    const pronoName = areaSheetNames(result.areaId).prono.replace(/'/g, "''");
    const lastRow = 12 + result.pronoRowCount;
    for (const columnIndex of valueColumns) {
      const column = excelColumn(columnIndex);
      terms.push(`SUMIF('${pronoName}'!$A$13:$A$${lastRow},$A${summaryRow},'${pronoName}'!$${column}$13:$${column}$${lastRow})`);
    }
  }
  return terms.length ? `=${terms.join('+')}` : '=0';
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

function buildAreaSummary(
  plan: AreaWorkbookPlan,
  monthly: MonthlyAggregate[],
  middleMissingPolicy: 'blank' | 'zero',
): SummaryMonthly[] {
  const rows: SummaryMonthly[] = monthly
    .filter((m) => !(m.missingKind === 'middle' && middleMissingPolicy === 'blank'))
    .map((m) => ({
      date: m.date,
      oil: m.oil,
      gas: m.gas,
      water: m.water,
      gross: m.gross,
      kind: 'hist',
    }));
  const last = monthly.at(-1);
  if (!last) return rows;

  const areaParams = resolveAreaParams(plan.defaults, plan.override);
  const months = plan.defaults.horizonYears * 12;
  const lastOil = lastNonMissing(monthly, 'oil');
  const lastGas = lastNonMissing(monthly, 'gas');
  const lastGross = lastNonMissing(monthly, 'gross');
  const rgp = (lastGas / Math.max(lastOil, 1)) * 1000;
  for (let i = 1; i <= months; i++) {
    const t = i / 12;
    const oil = evaluateForecast(areaParams.oilMethod, lastOil, areaParams.oilDi, areaParams.oilB, t);
    const gas = areaParams.gasMethod === 'RGP'
      ? (rgp * oil) / 1000
      : evaluateForecast(areaParams.gasMethod, lastGas, areaParams.gasDi, areaParams.gasB, t);
    const gross = evaluateForecast(areaParams.grossMethod, lastGross, areaParams.grossDi, areaParams.grossB, t);
    rows.push({
      date: addMonths(last.date, i),
      oil,
      gas,
      water: Math.max(gross - oil, 0),
      gross,
      kind: 'prono',
    });
  }
  return rows;
}
