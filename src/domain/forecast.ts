import type { AreaForecastOverride, AreaForecastParams, AreaWorkbookPlan, ForecastDefaults, ForecastMethod, MonthlyAggregate } from '../models/types';

type MonthlyValueKey = 'oil' | 'gas' | 'water' | 'gross' | 'oilWells' | 'gasWells' | 'injectorWells';

export const DEFAULT_DECLINE = {
  grossDi: 0.12,
  grossB: 0.7,
  oilDi: 0.12,
  oilB: 0.7,
  gasDi: 0.12,
  gasB: 0.7,
} as const;

export function resolveAreaParams(defaults: ForecastDefaults, override?: AreaForecastOverride): AreaForecastParams {
  return {
    grossMethod: override?.grossMethod ?? defaults.grossMethod,
    oilMethod: override?.oilMethod ?? defaults.oilMethod,
    gasMethod: override?.gasMethod ?? defaults.gasMethod,
    takeInitialFromHistory: override?.takeInitialFromHistory ?? defaults.takeInitialFromHistory,
    grossDi: override?.grossDi ?? DEFAULT_DECLINE.grossDi,
    grossB: override?.grossB ?? DEFAULT_DECLINE.grossB,
    oilDi: override?.oilDi ?? DEFAULT_DECLINE.oilDi,
    oilB: override?.oilB ?? DEFAULT_DECLINE.oilB,
    gasDi: override?.gasDi ?? DEFAULT_DECLINE.gasDi,
    gasB: override?.gasB ?? DEFAULT_DECLINE.gasB,
  };
}

export function resolveForecastMethods(plan: AreaWorkbookPlan): Pick<ForecastDefaults, 'grossMethod' | 'oilMethod' | 'gasMethod'> {
  return {
    grossMethod: plan.override?.grossMethod ?? plan.defaults.grossMethod,
    oilMethod: plan.override?.oilMethod ?? plan.defaults.oilMethod,
    gasMethod: plan.override?.gasMethod ?? plan.defaults.gasMethod,
  };
}

export function lastNonMissing(monthly: MonthlyAggregate[], key: MonthlyValueKey): number {
  for (let i = monthly.length - 1; i >= 0; i--) {
    const month = monthly[i];
    if (!month.missing && month[key] > 0) return month[key];
  }
  return 0;
}

export function evaluateForecast(method: ForecastMethod, initial: number, di: number, b: number, tYears: number): number {
  if (!Number.isFinite(initial) || initial <= 0) return 0;
  if (method === 'Constante') return initial;
  if (method === 'Declinación Exp.') return initial * Math.exp(-di * tYears);
  if (method === 'Declinación Hip.' || method === 'HypMod' || method === 'Rap Np') {
    return initial / Math.pow(1 + b * di * tYears, 1 / b);
  }
  return initial;
}

export function forecastFormula(
  methodCell: string,
  initialValue: number | string,
  diCell: string,
  bCell: string,
  tYears: number,
  rgpCell?: string,
  oilReference?: string | number,
): string {
  const initial = typeof initialValue === 'string' ? initialValue : Number.isFinite(initialValue) ? initialValue : 0;
  const oil = oilReference ?? initial;
  const t = Number(tYears.toFixed(6));
  return `=IF(${methodCell}="Constante",${initial},IF(${methodCell}="Declinación Exp.",${initial}*EXP(-${diCell}*${t}),IF(${methodCell}="Declinación Hip.",${initial}/POWER(1+${bCell}*${diCell}*${t},1/${bCell}),IF(${methodCell}="HypMod",${initial}/POWER(1+${bCell}*${diCell}*${t},1/${bCell}),IF(${methodCell}="RGP",${rgpCell ?? 0}*${oil}/1000,IF(${methodCell}="Rap Np",${initial}/POWER(1+${bCell}*${diCell}*${t},1/${bCell}),${initial}))))))`;
}

export function addMonths(date: string, offset: number): string {
  const match = /^(\d{4})-(\d{2})/.exec(date);
  if (!match) return '';
  const totalMonths = Number(match[1]) * 12 + (Number(match[2]) - 1) + offset;
  const year = Math.floor(totalMonths / 12);
  const month = (totalMonths % 12) + 1;
  return `${year}-${String(month).padStart(2, '0')}-01`;
}

export function nextMonth(date?: string): string {
  if (!date) return '';
  return addMonths(date, 1);
}
