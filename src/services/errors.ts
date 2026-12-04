export type CapivErrorOrigin =
  | 'capiv_official'
  | 'capiv_proxy'
  | 'network'
  | 'excel'
  | 'data'
  | 'cancelled';

export interface CapivErrorInfo {
  origin: CapivErrorOrigin;
  badge: string;
  title: string;
  detail: string;
  technical: string;
  httpStatus?: number;
  retryable: boolean;
}

const ORIGIN_BADGE: Record<CapivErrorOrigin, string> = {
  capiv_official: 'Capítulo IV caído',
  capiv_proxy: 'Servicio CapIV',
  network: 'Sin conexión',
  excel: 'Error de Excel',
  data: 'Datos',
  cancelled: 'Cancelado',
};

export class CapivError extends Error {
  readonly origin: CapivErrorOrigin;
  readonly title: string;
  readonly detail: string;
  readonly technical: string;
  readonly httpStatus?: number;
  readonly retryable: boolean;

  constructor(options: {
    origin: CapivErrorOrigin;
    title: string;
    detail: string;
    technical?: string;
    httpStatus?: number;
    retryable?: boolean;
    cause?: unknown;
  }) {
    super(`${options.title}. ${options.detail}`);
    this.name = 'CapivError';
    this.origin = options.origin;
    this.title = options.title;
    this.detail = options.detail;
    this.technical = options.technical ?? options.detail;
    this.httpStatus = options.httpStatus;
    this.retryable = options.retryable ?? (options.origin !== 'cancelled' && options.origin !== 'data');
    if (options.cause !== undefined) {
      (this as { cause?: unknown }).cause = options.cause;
    }
  }

  toInfo(): CapivErrorInfo {
    return {
      origin: this.origin,
      badge: ORIGIN_BADGE[this.origin],
      title: this.title,
      detail: this.detail,
      technical: this.technical,
      httpStatus: this.httpStatus,
      retryable: this.retryable,
    };
  }
}

export function isCancelledError(error: unknown): boolean {
  if (error instanceof CapivError) return error.origin === 'cancelled';
  return error instanceof Error && error.name === 'AbortError';
}

export function classifyError(error: unknown, fallbackOrigin: CapivErrorOrigin = 'data'): CapivErrorInfo {
  if (error instanceof CapivError) return error.toInfo();

  if (error instanceof Error && error.name === 'AbortError') {
    return {
      origin: 'cancelled',
      badge: ORIGIN_BADGE.cancelled,
      title: 'Operación cancelada',
      detail: 'Se detuvo la descarga a pedido del usuario.',
      technical: 'AbortError',
      retryable: true,
    };
  }

  const rawMessage = error instanceof Error ? error.message : String(error);

  if (isExcelError(error, rawMessage)) {
    const debugInfo = extractOfficeDebugInfo(error);
    return {
      origin: 'excel',
      badge: ORIGIN_BADGE.excel,
      title: 'Excel devolvió un error al trabajar con el libro',
      detail: 'Verificá que no haya una celda en modo edición, una hoja protegida o el libro en solo lectura, y reintentá.',
      technical: debugInfo ? `${rawMessage} (${debugInfo})` : rawMessage,
      retryable: true,
    };
  }

  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    return {
      origin: 'network',
      badge: ORIGIN_BADGE.network,
      title: 'Sin conexión a internet',
      detail: 'Tu equipo aparece sin acceso a la red. Verificá tu conexión o VPN y reintentá.',
      technical: rawMessage,
      retryable: true,
    };
  }

  if (/cat[aá]logo oficial|cap[ií]tulo iv|datos\.gob\.ar|datos\.energia\.gob\.ar|fuente oficial/i.test(rawMessage)) {
    return {
      origin: 'capiv_official',
      badge: ORIGIN_BADGE.capiv_official,
      title: 'La fuente oficial de Capítulo IV no responde',
      detail: 'El portal oficial (datos.gob.ar / Energía) devolvió un error. No es un problema de tu Excel.',
      technical: rawMessage,
      retryable: true,
    };
  }

  if (/failed to fetch|networkerror|load failed|err_network/i.test(rawMessage)) {
    return {
      origin: 'network',
      badge: ORIGIN_BADGE.network,
      title: 'No se pudo establecer la conexión',
      detail: 'Verificá tu conexión a internet o VPN corporativa. Si seguís conectado, puede estar caído el servicio de CapIV.',
      technical: rawMessage,
      retryable: true,
    };
  }

  return {
    origin: fallbackOrigin,
    badge: ORIGIN_BADGE[fallbackOrigin],
    title: fallbackOrigin === 'capiv_proxy'
      ? 'El servicio de CapIV no respondió'
      : 'No se pudo completar la operación',
    detail: rawMessage,
    technical: rawMessage,
    retryable: fallbackOrigin !== 'data',
  };
}

export function formatDiagnosticReport(step: string, info: CapivErrorInfo, version: string): string {
  const lines = [
    `CapIV ${version} · Diagnóstico`,
    `Fecha: ${new Date().toISOString()}`,
    `Paso: ${step}`,
    `Origen: ${info.badge} (${info.origin})`,
    `Resumen: ${info.title}`,
    `Detalle: ${info.detail}`,
    `Técnico: ${info.technical}`,
  ];
  if (info.httpStatus) lines.push(`HTTP: ${info.httpStatus}`);
  return lines.join('\n');
}

function isExcelError(error: unknown, message: string): boolean {
  if (error && typeof error === 'object') {
    const candidate = error as { name?: string; code?: string; debugInfo?: unknown };
    if (candidate.debugInfo !== undefined) return true;
    if (candidate.name === 'RichApi.Error') return true;
    if (typeof candidate.code === 'string' && /GeneralException|InvalidArgument|ItemNotFound|ItemAlreadyExists|AccessDenied|ApiNotFound/i.test(candidate.code)) {
      return true;
    }
  }
  return /RichApi\.Error|GeneralException|ExcelApi|Office\.js/i.test(message);
}

function extractOfficeDebugInfo(error: unknown): string {
  if (!error || typeof error !== 'object') return '';
  const candidate = error as { code?: string; debugInfo?: { errorLocation?: string; code?: string; message?: string } };
  const parts: string[] = [];
  if (candidate.code) parts.push(candidate.code);
  if (candidate.debugInfo?.errorLocation) parts.push(`en ${candidate.debugInfo.errorLocation}`);
  return parts.join(' ');
}
