import { addMonths, DEFAULT_DECLINE, forecastFormula, lastNonMissing, nextMonth } from '../domain/forecast';
import type { AreaForecastOverrideField, AreaWorkbookPlan, MonthlyAggregate, ProductionRecord } from '../models/types';
import { appendDebug, createDebugEntry, DebugBuffer, ensureDebugSheet } from './debugSheet';
import { writeForecastCharts } from './forecastCharts';
import { areaSheetNames } from './names';
import { getOrAddSheet, safeFreezeRows, writeMatrix, writeTable, writeTableChunked, writeTitle } from './sheetLayout';

interface PreservedSettings {
  prono?: {
    methods: (string | number)[][];
    decline: (string | number)[][];
    initials: (string | number)[][];
  };
  pozos?: {
    switches: (string | number)[][];
    decline: (string | number)[][];
  };
}

export async function writeAreaSheets(
  plan: AreaWorkbookPlan,
  records: ProductionRecord[],
  monthly: MonthlyAggregate[],
  warnings: string[],
  middleMissingPolicy: 'blank' | 'zero',
): Promise<void> {
  await writeAreaDataSheets(plan, records, monthly, warnings, middleMissingPolicy);
  await writeAreaForecastSheets(plan, monthly, middleMissingPolicy);
}

export async function writeAreaDataSheets(
  plan: AreaWorkbookPlan,
  records: ProductionRecord[],
  monthly: MonthlyAggregate[],
  warnings: string[],
  middleMissingPolicy: 'blank' | 'zero',
  debug?: DebugBuffer,
): Promise<void> {
  const names = areaSheetNames(plan.selection.areaId);
  await Excel.run(async (context) => {
    await ensureDebugSheet(context);
    if (plan.mode === 'regenerate') {
      await deleteIfExists(context, [names.hdp, names.detalle]);
    }
    await context.sync();
  });

  await writeAreaSheet(plan.selection.areaId, 'HDP', names.hdp, async (hdp, context) => {
    writeTitle(hdp, `Histórico de producción - ${plan.selection.areaId}`, plan.selection.areaName);
    writeHdpParams(hdp, plan, monthly, warnings, middleMissingPolicy);
    writeHdpTable(hdp, plan, monthly, middleMissingPolicy);
    await context.sync();
    await safeFreezeRows(context, hdp, 9);
  }, debug);

  await writeAreaSheet(plan.selection.areaId, 'Detalle', names.detalle, async (detalle, context) => {
    await writeDetailSheet(context, detalle, records);
    await context.sync();
    await safeFreezeRows(context, detalle, 4);
  }, debug);
}

export async function writeAreaForecastSheets(
  plan: AreaWorkbookPlan,
  monthly: MonthlyAggregate[],
  middleMissingPolicy: 'blank' | 'zero',
  applyOverrideFields: AreaForecastOverrideField[] = [],
  debug?: DebugBuffer,
): Promise<void> {
  const names = areaSheetNames(plan.selection.areaId);
  const preserved = plan.mode === 'update' ? await readExistingSettings(names.prono, names.pozos) : undefined;
  if (plan.mode === 'regenerate') {
    await Excel.run(async (context) => {
      await deleteIfExists(context, [names.prono, names.pozos, names.graficos]);
      await context.sync();
    });
  }

  await writeAreaSheet(plan.selection.areaId, 'Prono', names.prono, async (prono, context) => {
    writePronoSheet(prono, plan, monthly, middleMissingPolicy);
    if (preserved?.prono) restorePronoSettings(prono, preserved.prono);
    if (applyOverrideFields.length > 0) applyPlanSettings(prono, plan, applyOverrideFields);
    await context.sync();
    await safeFreezeRows(context, prono, 12);
  }, debug);

  await writeAreaSheet(plan.selection.areaId, 'Pozos', names.pozos, async (pozos, context) => {
    writePozosSheet(pozos, plan, monthly, middleMissingPolicy);
    if (preserved?.pozos) restorePozosSettings(pozos, preserved.pozos);
    await context.sync();
    await safeFreezeRows(context, pozos, 9);
  }, debug);

  await writeAreaSheet(plan.selection.areaId, 'Graficos', names.graficos, async (graficos, context) => {
    await writeChartsSheet(graficos, plan, monthly.length, context);
  }, debug);
}

async function readExistingSettings(pronoName: string, pozosName: string): Promise<PreservedSettings> {
  return Excel.run(async (context) => {
    const output: PreservedSettings = {};
    const prono = context.workbook.worksheets.getItemOrNullObject(pronoName);
    const pozos = context.workbook.worksheets.getItemOrNullObject(pozosName);
    prono.load('isNullObject');
    pozos.load('isNullObject');
    await context.sync();

    let methods: Excel.Range | undefined;
    let pronoDecline: Excel.Range | undefined;
    let initials: Excel.Range | undefined;
    let switches: Excel.Range | undefined;
    let pozosDecline: Excel.Range | undefined;

    if (!prono.isNullObject) {
      methods = prono.getRange('B4:B7');
      pronoDecline = prono.getRange('E4:E10');
      initials = prono.getRange('H4:H6');
      methods.load('values');
      pronoDecline.load('values');
      initials.load('values');
    }
    if (!pozos.isNullObject) {
      switches = pozos.getRange('B4:B6');
      pozosDecline = pozos.getRange('E4:E6');
      switches.load('values');
      pozosDecline.load('values');
    }
    if (methods || switches) {
      await context.sync();
    }

    if (methods && pronoDecline && initials) {
      output.prono = { methods: methods.values, decline: pronoDecline.values, initials: initials.values };
    }
    if (switches && pozosDecline) {
      output.pozos = { switches: switches.values, decline: pozosDecline.values };
    }
    return output;
  });
}

function restorePronoSettings(sheet: Excel.Worksheet, settings: NonNullable<PreservedSettings['prono']>): void {
  sheet.getRange('B4:B7').values = settings.methods;
  sheet.getRange('E4:E10').values = settings.decline;
  sheet.getRange('H4:H6').values = settings.initials;
}

function restorePozosSettings(sheet: Excel.Worksheet, settings: NonNullable<PreservedSettings['pozos']>): void {
  sheet.getRange('B4:B6').values = settings.switches;
  sheet.getRange('E4:E6').values = settings.decline;
}

function applyPlanSettings(sheet: Excel.Worksheet, plan: AreaWorkbookPlan, fields: AreaForecastOverrideField[]): void {
  const override = plan.override;
  const values: Partial<Record<AreaForecastOverrideField, string | number>> = {
    grossMethod: override?.grossMethod ?? plan.defaults.grossMethod,
    oilMethod: override?.oilMethod ?? plan.defaults.oilMethod,
    gasMethod: override?.gasMethod ?? plan.defaults.gasMethod,
    takeInitialFromHistory: (override?.takeInitialFromHistory ?? plan.defaults.takeInitialFromHistory) ? 'Sí' : 'No',
    grossDi: override?.grossDi ?? DEFAULT_DECLINE.grossDi,
    grossB: override?.grossB ?? DEFAULT_DECLINE.grossB,
    oilDi: override?.oilDi ?? DEFAULT_DECLINE.oilDi,
    oilB: override?.oilB ?? DEFAULT_DECLINE.oilB,
    gasDi: override?.gasDi ?? DEFAULT_DECLINE.gasDi,
    gasB: override?.gasB ?? DEFAULT_DECLINE.gasB,
  };
  const cells: Partial<Record<AreaForecastOverrideField, string>> = {
    grossMethod: 'B4',
    oilMethod: 'B5',
    gasMethod: 'B6',
    takeInitialFromHistory: 'B7',
    grossDi: 'E4',
    grossB: 'E5',
    oilDi: 'E6',
    oilB: 'E7',
    gasDi: 'E8',
    gasB: 'E9',
  };
  for (const field of fields) {
    const cell = cells[field];
    const value = values[field];
    if (cell && value !== undefined) sheet.getRange(cell).values = [[value]];
  }
}

async function writeAreaSheet(
  areaId: string,
  sheetStep: string,
  sheetName: string,
  writer: (sheet: Excel.Worksheet, context: Excel.RequestContext) => Promise<void> | void,
  debug?: DebugBuffer,
): Promise<void> {
  const log = async (status: 'info' | 'ok' | 'error', detail: string) => {
    if (debug) debug.push(areaId, status, detail);
    else await appendDebug(createDebugEntry(areaId, status, detail));
  };

  await log('info', `Escribiendo hoja ${sheetStep}`);
  try {
    await Excel.run(async (context) => {
      const sheet = await getOrAddSheet(context, sheetName);
      const charts = sheet.charts;
      charts.load('items');
      await context.sync();
      for (const chart of charts.items) chart.delete();
      sheet.getRange().clear();
      sheet.getRange('A1:H2').unmerge();
      await context.sync();

      await writer(sheet, context);
      await context.sync();
    });
    await log('ok', `Hoja ${sheetStep} escrita`);
  } catch (error) {
    const detail = error instanceof Error ? error.message : String(error);
    await log('error', `Fallo hoja ${sheetStep}: ${detail}`);
    throw error;
  }
}

async function deleteIfExists(context: Excel.RequestContext, names: string[]): Promise<void> {
  const lookups = names.map((name) => {
    const sheet = context.workbook.worksheets.getItemOrNullObject(name);
    sheet.load('isNullObject');
    return sheet;
  });
  await context.sync();
  for (const sheet of lookups) {
    if (!sheet.isNullObject) sheet.delete();
  }
}

function writeHdpParams(
  sheet: Excel.Worksheet,
  plan: AreaWorkbookPlan,
  monthly: MonthlyAggregate[],
  warnings: string[],
  middleMissingPolicy: 'blank' | 'zero',
): void {
  writeMatrix(sheet, 'A4', [
    ['Provincia', plan.selection.province],
    ['Area', `${plan.selection.areaId} - ${plan.selection.areaName}`],
    ['Último mes publicado', monthly.at(-1)?.date ?? 'Sin datos'],
    ['Advertencias intermedias', warnings.length ? warnings.join(', ') : 'Sin advertencias'],
    ['Política de faltantes', warnings.length ? (middleMissingPolicy === 'blank' ? 'Vacío' : 'Cero') : 'No aplica'],
  ], `Parámetros HDP ${plan.selection.areaId}`);
}

function writeHdpTable(
  sheet: Excel.Worksheet,
  plan: AreaWorkbookPlan,
  monthly: MonthlyAggregate[],
  middleMissingPolicy: 'blank' | 'zero',
): void {
  const headers = ['Fecha', 'Petróleo', 'Gas', 'Agua', 'Bruta', 'Agua iny.', 'Pozos petróleo', 'Pozos gas', 'Inyectores', 'Faltante'];
  const rows = monthly.map((m) => [
    m.date,
    maybeBlank(m, m.oil, middleMissingPolicy),
    maybeBlank(m, m.gas, middleMissingPolicy),
    maybeBlank(m, m.water, middleMissingPolicy),
    maybeBlank(m, m.gross, middleMissingPolicy),
    maybeBlank(m, m.waterInjection, middleMissingPolicy),
    maybeBlank(m, m.oilWells, middleMissingPolicy),
    maybeBlank(m, m.gasWells, middleMissingPolicy),
    maybeBlank(m, m.injectorWells, middleMissingPolicy),
    m.missingKind === 'leading' ? 'Inicio' : m.missingKind === 'middle' ? 'Intermedio' : '',
  ]);
  writeTable(sheet, 'A9:J9', headers, rows, `HDP ${plan.selection.areaId}`);
}

function writePronoSheet(
  sheet: Excel.Worksheet,
  plan: AreaWorkbookPlan,
  monthly: MonthlyAggregate[],
  middleMissingPolicy: 'blank' | 'zero',
): void {
  writeTitle(sheet, `Pronóstico de producción - ${plan.selection.areaId}`, plan.selection.areaName);
  const override = plan.override;
  const gross = override?.grossMethod ?? plan.defaults.grossMethod;
  const oil = override?.oilMethod ?? plan.defaults.oilMethod;
  const gas = override?.gasMethod ?? plan.defaults.gasMethod;
  const takeInitial = override?.takeInitialFromHistory ?? plan.defaults.takeInitialFromHistory;

  writeMatrix(sheet, 'A4', [
    ['Método bruta', gross],
    ['Método petróleo', oil],
    ['Método gas', gas],
    ['Tomar inicial de historia', takeInitial ? 'Sí' : 'No'],
    ['Horizonte años', plan.defaults.horizonYears],
    ['Inicio pronóstico', nextMonth(monthly.at(-1)?.date)],
    ['Nota', 'Celdas de supuestos editables. Actualizar resumen desde el taskpane.'],
  ], `Parametros Prono ${plan.selection.areaId}`);
  sheet.getRange('B4').dataValidation.rule = { list: { inCellDropDown: true, source: 'Constante,HypMod,Declinación Hip.,Declinación Exp.' } };
  sheet.getRange('B5').dataValidation.rule = { list: { inCellDropDown: true, source: 'Constante,HypMod,Declinación Hip.,Declinación Exp.,Rap Np' } };
  sheet.getRange('B6').dataValidation.rule = { list: { inCellDropDown: true, source: 'Constante,HypMod,Declinación Hip.,Declinación Exp.,RGP' } };
  sheet.getRange('B7').dataValidation.rule = { list: { inCellDropDown: true, source: 'Sí,No' } };

  const lastOil = lastNonMissing(monthly, 'oil');
  const lastGas = lastNonMissing(monthly, 'gas');
  const lastGross = lastNonMissing(monthly, 'gross');

  writeMatrix(sheet, 'D4', [
    ['Di bruta anual', override?.grossDi ?? DEFAULT_DECLINE.grossDi],
    ['b bruta', override?.grossB ?? DEFAULT_DECLINE.grossB],
    ['Di petróleo anual', override?.oilDi ?? DEFAULT_DECLINE.oilDi],
    ['b petróleo', override?.oilB ?? DEFAULT_DECLINE.oilB],
    ['Di gas anual', override?.gasDi ?? DEFAULT_DECLINE.gasDi],
    ['b gas', override?.gasB ?? DEFAULT_DECLINE.gasB],
    ['RGP constante', (lastGas / Math.max(lastOil, 1)) * 1000],
  ], `Supuestos Prono ${plan.selection.areaId}`);

  writeMatrix(sheet, 'G4', [
    ['Inicial bruta manual', lastGross],
    ['Inicial petróleo manual', lastOil],
    ['Inicial gas manual', lastGas],
  ], `Iniciales Prono ${plan.selection.areaId}`);

  const headers = [
    'Fecha', 'Petróleo hist.', 'Petróleo prono', 'Gas hist.', 'Gas prono',
    'Bruta hist.', 'Bruta prono', 'Agua hist.', 'Agua prono', 'Wcut', 'RGP', 'RAP',
    'Agua iny. hist.',
  ];
  const rows: (string | number)[][] = monthly.map((m) => [
    m.date,
    maybeBlank(m, m.oil, middleMissingPolicy),
    '',
    maybeBlank(m, m.gas, middleMissingPolicy),
    '',
    maybeBlank(m, m.gross, middleMissingPolicy),
    '',
    maybeBlank(m, m.water, middleMissingPolicy),
    '',
    m.gross ? m.water / m.gross : '',
    m.oil ? (m.gas / m.oil) * 1000 : '',
    m.oil ? m.water / m.oil : '',
    maybeBlank(m, m.waterInjection, middleMissingPolicy),
  ]);
  const last = monthly.at(-1);
  if (last) {
    const months = plan.defaults.horizonYears * 12;
    const oilInitial = `IF($B$7="Sí",${lastOil},$H$5)`;
    const gasInitial = `IF($B$7="Sí",${lastGas},$H$6)`;
    const grossInitial = `IF($B$7="Sí",${lastGross},$H$4)`;
    for (let i = 1; i <= months; i++) {
      const tYears = i / 12;
      const rowNumber = 12 + rows.length + 1;
      rows.push([
        addMonths(last.date, i),
        '',
        forecastFormula('$B$5', oilInitial, '$E$6', '$E$7', tYears),
        '',
        forecastFormula('$B$6', gasInitial, '$E$8', '$E$9', tYears, '$E$10', `C${rowNumber}`),
        '',
        forecastFormula('$B$4', grossInitial, '$E$4', '$E$5', tYears),
        '',
        `=MAX(G${rowNumber}-C${rowNumber},0)`,
        `=IF(G${rowNumber}>0,I${rowNumber}/G${rowNumber},"")`,
        `=IF(C${rowNumber}>0,E${rowNumber}/C${rowNumber}*1000,"")`,
        `=IF(C${rowNumber}>0,I${rowNumber}/C${rowNumber},"")`,
        '',
      ]);
    }
  }
  writeTable(sheet, 'A12:M12', headers, rows, `Prono ${plan.selection.areaId}`);
}

function writePozosSheet(
  sheet: Excel.Worksheet,
  plan: AreaWorkbookPlan,
  monthly: MonthlyAggregate[],
  middleMissingPolicy: 'blank' | 'zero',
): void {
  writeTitle(sheet, 'Pronóstico de pozos', 'Cantidad histórica y supuestos editables');
  writeMatrix(sheet, 'A4', [
    ['Tomar pozos petróleo de historia', 'Sí'],
    ['Tomar pozos gas de historia', 'Sí'],
    ['Tomar inyectores de historia', 'Sí'],
    ['Método', 'Declinación exponencial'],
  ], `Parametros Pozos ${plan.selection.areaId}`);
  sheet.getRange('B4:B6').dataValidation.rule = { list: { inCellDropDown: true, source: 'Sí,No' } };
  writeMatrix(sheet, 'D4', [
    ['Di pozos petróleo anual', 0.04],
    ['Di pozos gas anual', 0.04],
    ['Di inyectores anual', 0.03],
  ], `Supuestos Pozos ${plan.selection.areaId}`);

  const headers = ['Fecha', 'Pozos petróleo', 'Pozos gas', 'Inyectores'];
  const rows = monthly.map((m) => [
    m.date,
    maybeBlank(m, m.oilWells, middleMissingPolicy),
    maybeBlank(m, m.gasWells, middleMissingPolicy),
    maybeBlank(m, m.injectorWells, middleMissingPolicy),
  ]);
  const last = monthly.at(-1);
  if (last) {
    const months = plan.defaults.horizonYears * 12;
    const lastOilWells = lastNonMissing(monthly, 'oilWells');
    const lastGasWells = lastNonMissing(monthly, 'gasWells');
    const lastInjectors = lastNonMissing(monthly, 'injectorWells');
    for (let i = 1; i <= months; i++) {
      const t = Number((i / 12).toFixed(6));
      rows.push([
        addMonths(last.date, i),
        `=IF($B$4="Sí",${lastOilWells}*EXP(-$E$4*${t}),${lastOilWells})`,
        `=IF($B$5="Sí",${lastGasWells}*EXP(-$E$5*${t}),${lastGasWells})`,
        `=IF($B$6="Sí",${lastInjectors}*EXP(-$E$6*${t}),${lastInjectors})`,
      ]);
    }
  }
  writeTable(sheet, 'A9:D9', headers, rows, 'Prono Pozos');
}

async function writeDetailSheet(context: Excel.RequestContext, sheet: Excel.Worksheet, records: ProductionRecord[]): Promise<void> {
  writeTitle(sheet, 'Detalle Capítulo IV', 'Pozo-mes descargado');
  const headers = ['Año', 'Mes', 'Área', 'Pozo', 'Id pozo', 'Petróleo', 'Gas', 'Agua', 'Agua iny.'];
  const rows = records.map((r) => [r.year, r.month, r.areaId, r.wellName, r.wellId, r.oil, r.gas, r.water, r.waterInjection]);
  await writeTableChunked(context, sheet, 'A4:I4', headers, rows, 'Detalle Capitulo IV');
}

async function writeChartsSheet(
  sheet: Excel.Worksheet,
  plan: AreaWorkbookPlan,
  historyMonths: number,
  context?: Excel.RequestContext,
): Promise<void> {
  const names = areaSheetNames(plan.selection.areaId);
  const forecastMonths = plan.defaults.horizonYears * 12;
  const totalMonths = Math.max(1, historyMonths + forecastMonths);
  writeTitle(sheet, `Gráficos técnicos - ${plan.selection.areaId}`, 'Histórico y pronóstico separados por variable');
  await writeForecastCharts(sheet, { prono: names.prono, pozos: names.pozos }, totalMonths, historyMonths, context);
}

function maybeBlank(month: MonthlyAggregate, value: number, middleMissingPolicy: 'blank' | 'zero'): string | number {
  if (month.missingKind === 'middle' && middleMissingPolicy === 'blank') return '';
  return value;
}
