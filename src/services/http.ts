import { CapivError } from './errors';

export const USER_AGENT =
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36';

declare const CAPIV_PROXY_BASE_URL: string;

export interface FetchRetryOptions {
  attempts?: number;
  timeoutMs?: number;
  signal?: AbortSignal;
}

interface AttemptFailure {
  status?: number;
  headerSource: string;
  body: string;
  error: unknown;
  timedOut: boolean;
}

const DEFAULT_TIMEOUT_MS = 30_000;
const RETRY_DELAYS_MS = [400, 1_000, 2_200, 4_000];

export function isProxyConfigured(): boolean {
  return Boolean(activeProxyBase());
}

/**
 * Fetches with retries and keeps the per-attempt timeout + caller AbortSignal
 * active through the entire body consumption callback `consume`.
 */
export async function fetchWithRetryAndRead<T>(
  url: string,
  options: FetchRetryOptions,
  consume: (response: Response, attemptSignal?: AbortSignal) => Promise<T>,
): Promise<{ response: Response; data: T }> {
  const attempts = Math.max(1, options.attempts ?? 3);
  const timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS;
  const externalSignal = options.signal;

  throwIfCancelled(externalSignal);

  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    throw new CapivError({
      origin: 'network',
      title: 'Sin conexión a internet',
      detail: 'Tu equipo aparece sin acceso a la red. Verificá tu conexión o VPN y reintentá.',
      technical: 'navigator.onLine === false',
      retryable: true,
    });
  }

  const requestUrl = proxiedUrl(url);
  const viaProxy = isProxyRequest(requestUrl);
  let lastAttempt: AttemptFailure = {
    headerSource: '',
    body: '',
    error: new Error('Sin respuesta'),
    timedOut: false,
  };

  for (let attempt = 1; attempt <= attempts; attempt++) {
    throwIfCancelled(externalSignal);

    // Reset per-attempt evidence so a transport failure never inherits an older attempt's HTTP metadata.
    const currentAttempt: AttemptFailure = {
      headerSource: '',
      body: '',
      error: undefined,
      timedOut: false,
    };

    const { signal, cleanup, didTimeout } = createAttemptSignal(timeoutMs, externalSignal);
    try {
      const response = await fetch(requestUrl, signal ? { signal } : undefined);
      if (response.ok || (response.status < 500 && response.status !== 429)) {
        const data = await consume(response, signal);
        cleanup();
        return { response, data };
      }

      currentAttempt.status = response.status;
      currentAttempt.headerSource = (response.headers.get('x-capiv-error-source') || '').trim();
      currentAttempt.body = await safeReadErrorText(response);
      currentAttempt.error = new Error(
        `HTTP ${response.status}${currentAttempt.body ? `: ${currentAttempt.body}` : ''}`,
      );
      lastAttempt = currentAttempt;
      cleanup();

      // Upstream 404 wrapped as 502 won't recover on immediate retry.
      if (currentAttempt.headerSource === 'capiv-official' && /\bHTTP 404\b/i.test(currentAttempt.body)) {
        break;
      }
    } catch (error) {
      const timedOut = didTimeout();
      cleanup();
      if (externalSignal?.aborted || (error instanceof CapivError && error.origin === 'cancelled')) {
        throw new CapivError({
          origin: 'cancelled',
          title: 'Operación cancelada',
          detail: 'La descarga fue cancelada.',
          technical: 'AbortError by user',
          retryable: false,
          cause: error,
        });
      }
      // Re-throw non-retryable validation/data errors produced inside consume().
      if (error instanceof CapivError && !error.retryable) {
        throw error;
      }
      currentAttempt.timedOut = timedOut;
      currentAttempt.error = timedOut
        ? new Error(`Tiempo de espera agotado (${Math.round(timeoutMs / 1000)} s)`)
        : error;
      lastAttempt = currentAttempt;
    }

    if (attempt < attempts) {
      const waitMs = RETRY_DELAYS_MS[Math.min(attempt - 1, RETRY_DELAYS_MS.length - 1)];
      await waitWithSignal(waitMs, externalSignal);
    }
  }

  throw buildFetchError(viaProxy, lastAttempt);
}

export async function fetchWithRetry(
  url: string,
  attemptsOrOptions: number | FetchRetryOptions = 3,
): Promise<Response> {
  const options: FetchRetryOptions = typeof attemptsOrOptions === 'number'
    ? { attempts: attemptsOrOptions }
    : attemptsOrOptions;
  const { response } = await fetchWithRetryAndRead(url, options, async (res) => res);
  return response;
}

export function healthProxyUrl(refresh = false): string | undefined {
  const proxyBase = activeProxyBase();
  if (!proxyBase) return undefined;
  const separator = proxyBase.includes('?') ? '&' : '?';
  return `${proxyBase}${separator}health=1${refresh ? '&refresh=1' : ''}`;
}

export function catalogProxyUrl(): string | undefined {
  const proxyBase = activeProxyBase();
  if (!proxyBase) return undefined;
  return `${proxyBase}${proxyBase.includes('?') ? '&' : '?'}catalog=1`;
}

export function resourceCatalogProxyUrl(): string | undefined {
  const proxyBase = activeProxyBase();
  if (!proxyBase) return undefined;
  return `${proxyBase}${proxyBase.includes('?') ? '&' : '?'}resources=1`;
}

export function batchProductionProxyUrl(areaId: string, years: number[]): string | undefined {
  const proxyBase = activeProxyBase();
  if (!proxyBase || years.length === 0) return undefined;
  const separator = proxyBase.includes('?') ? '&' : '?';
  const sorted = [...new Set(years)].sort((a, b) => a - b);
  return `${proxyBase}${separator}production=1&areaId=${encodeURIComponent(areaId)}&years=${sorted.join(',')}`;
}

export function filteredProductionProxyUrl(url: string, areaId: string): string | undefined {
  const proxyBase = activeProxyBase();
  if (!proxyBase) return undefined;
  const proxyUrl = proxyBase.includes('{url}')
    ? proxyBase.replace('{url}', encodeURIComponent(url))
    : `${proxyBase}${proxyBase.includes('?') ? '&' : '?'}url=${encodeURIComponent(url)}`;
  return `${proxyUrl}&areaId=${encodeURIComponent(areaId)}`;
}

export function throwIfCancelled(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw new CapivError({
      origin: 'cancelled',
      title: 'Operación cancelada',
      detail: 'La descarga fue cancelada.',
      technical: 'AbortSignal aborted',
      retryable: false,
    });
  }
}

function activeProxyBase(): string | undefined {
  if (typeof window === 'undefined') return undefined;
  const host = window.location.hostname;
  if (host === 'localhost' || host === '127.0.0.1') return undefined;
  const proxyBase = typeof CAPIV_PROXY_BASE_URL === 'string' ? CAPIV_PROXY_BASE_URL.trim() : '';
  return proxyBase || undefined;
}

function proxiedUrl(url: string): string {
  if (typeof window === 'undefined') return url;
  const host = window.location.hostname;
  const target = new URL(url);
  if (target.hostname !== 'datos.gob.ar' && target.hostname !== 'datos.energia.gob.ar') return url;
  if (host === 'localhost' || host === '127.0.0.1') {
    return `/capiv-proxy?url=${encodeURIComponent(url)}`;
  }
  const proxyBase = activeProxyBase();
  if (proxyBase) {
    return proxyBase.includes('{url}')
      ? proxyBase.replace('{url}', encodeURIComponent(url))
      : `${proxyBase}${proxyBase.includes('?') ? '&' : '?'}url=${encodeURIComponent(url)}`;
  }
  throw new CapivError({
    origin: 'capiv_proxy',
    title: 'Servicio HTTPS de CapIV no configurado',
    detail: 'Esta publicación no tiene configurado el proxy de CapIV. Contactá al equipo de Transformación Digital.',
    technical: 'Missing CAPIV_PROXY_BASE_URL',
    retryable: false,
  });
}

function isProxyRequest(requestUrl: string): boolean {
  if (requestUrl.startsWith('/capiv-proxy')) return false;
  const proxyBase = activeProxyBase();
  if (!proxyBase) return false;
  const basePrefix = proxyBase.split('?')[0].replace(/\{url\}.*$/, '');
  return requestUrl.startsWith(basePrefix);
}

function buildFetchError(viaProxy: boolean, attempt: AttemptFailure): CapivError {
  if (attempt.error instanceof CapivError) return attempt.error;
  const technical = attempt.error instanceof Error ? attempt.error.message : String(attempt.error);

  // Explicit proxy attribution headers always take precedence over body heuristics.
  if (attempt.headerSource === 'capiv-official') {
    return new CapivError({
      origin: 'capiv_official',
      title: 'Capítulo IV (datos.gob.ar) está caído o no responde',
      detail: 'El portal oficial de Energía devolvió un error. No es una falla de tu Excel ni de CapIV; reintentá en unos minutos.',
      technical,
      httpStatus: attempt.status,
      retryable: true,
    });
  }

  if (attempt.headerSource === 'capiv-proxy') {
    return new CapivError({
      origin: 'capiv_proxy',
      title: 'El servicio de CapIV (Quintana) devolvió un error',
      detail: 'El servidor intermedio de CapIV no pudo completar la solicitud. Reintentá o avisá al equipo de Transformación Digital.',
      technical,
      httpStatus: attempt.status,
      retryable: true,
    });
  }

  // Fallback heuristics only when no recognized header was returned.
  const bodyIndicatesOfficial = attempt.status !== undefined &&
    /datos\.gob\.ar|datos\.energia\.gob\.ar|cat[aá]logo oficial|fuente oficial|recurso anual|recurso de pozos/i.test(
      attempt.body,
    );

  if ((!viaProxy && attempt.status !== undefined) || bodyIndicatesOfficial) {
    return new CapivError({
      origin: 'capiv_official',
      title: 'Capítulo IV (datos.gob.ar) está caído o no responde',
      detail: 'El portal oficial de Energía devolvió un error. No es una falla de tu Excel ni de CapIV; reintentá en unos minutos.',
      technical,
      httpStatus: attempt.status,
      retryable: true,
    });
  }

  if (viaProxy && attempt.status !== undefined) {
    return new CapivError({
      origin: 'capiv_proxy',
      title: 'El servicio de CapIV (Quintana) devolvió un error',
      detail: 'El servidor intermedio de CapIV no pudo completar la solicitud. Reintentá o avisá al equipo de Transformación Digital.',
      technical,
      httpStatus: attempt.status,
      retryable: true,
    });
  }

  if (viaProxy) {
    return new CapivError({
      origin: 'network',
      title: 'No se pudo conectar con el servicio de CapIV',
      detail: 'Verificá tu conexión a internet o VPN. Si navegás con normalidad, el servicio de CapIV puede estar temporalmente caído.',
      technical,
      retryable: true,
    });
  }

  return new CapivError({
    origin: 'capiv_official',
    title: 'No se pudo conectar con Capítulo IV (datos.gob.ar)',
    detail: 'Verificá tu conexión a internet; si navegás con normalidad, el portal oficial de Capítulo IV está caído o lento.',
    technical,
    retryable: true,
  });
}

function createAttemptSignal(
  timeoutMs: number,
  externalSignal?: AbortSignal,
): { signal?: AbortSignal; cleanup: () => void; didTimeout: () => boolean } {
  if (typeof AbortController === 'undefined') {
    return { signal: externalSignal, cleanup: () => undefined, didTimeout: () => false };
  }
  const controller = new AbortController();
  let timedOut = false;
  const timer = timeoutMs > 0
    ? setTimeout(() => {
        timedOut = true;
        controller.abort();
      }, timeoutMs)
    : undefined;
  const onExternalAbort = () => controller.abort();
  externalSignal?.addEventListener('abort', onExternalAbort, { once: true });

  return {
    signal: controller.signal,
    cleanup: () => {
      if (timer !== undefined) clearTimeout(timer);
      externalSignal?.removeEventListener('abort', onExternalAbort);
    },
    didTimeout: () => timedOut,
  };
}

async function safeReadErrorText(response: Response): Promise<string> {
  try {
    return (await response.text()).trim().slice(0, 300);
  } catch {
    return '';
  }
}

function waitWithSignal(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(new CapivError({
        origin: 'cancelled',
        title: 'Operación cancelada',
        detail: 'La descarga fue cancelada.',
        technical: 'AbortSignal aborted during retry wait',
        retryable: false,
      }));
      return;
    }
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(timer);
      reject(new CapivError({
        origin: 'cancelled',
        title: 'Operación cancelada',
        detail: 'La descarga fue cancelada.',
        technical: 'AbortSignal aborted during retry wait',
        retryable: false,
      }));
    };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}
