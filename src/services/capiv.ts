import type { AreaCatalogItem, CapituloIvDownloadEventHandler, MonthlyAggregate, ProductionRecord } from '../models/types';
import { parseCsv, parseCsvLine } from './csv';
import { CapivError } from './errors';
import {
  batchProductionProxyUrl,
  catalogProxyUrl,
  fetchWithRetryAndRead,
  filteredProductionProxyUrl,
  healthProxyUrl,
  isProxyConfigured,
  resourceCatalogProxyUrl,
  throwIfCancelled,
} from './http';

const API_ACTION_URL = 'https://datos.energia.gob.ar/api/3/action';
const DATASET_ID = 'produccion-de-petroleo-y-gas-por-pozo';
const CATALOG_STORAGE_KEY = 'capiv:area-catalog:v1';
const RESOURCE_CATALOG_TTL_MS = 15 * 60 * 1000;
const PROXY_AREA_CONCURRENCY = 4;
const PROXY_YEAR_CONCURRENCY = 6;
const CSV_STREAM_TIMEOUT_MS = 120_000;
const BATCH_REQUEST_TIMEOUT_MS = 60_000;

interface CkanResource {
  id: string;
  name: string;
  format?: string;
  url: string;
  last_modified?: string;
}

export interface CapivResourceCatalog {
  wells: CkanResource;
  productionByYear: Record<number, CkanResource>;
}

export interface CatalogLoadProgress {
  step: 1 | 2 | 3;
  message: string;
}

export interface AreaProductionSource {
  sourceAreaId: string;
  siglaPattern?: RegExp;
  note?: string;
}

export interface CachedCatalog {
  items: AreaCatalogItem[];
  cachedAt: string;
}

export interface ServiceHealth {
  overall: 'ok' | 'mirror_only' | 'capiv_down' | 'proxy_down' | 'offline';
  checkedAt: string;
  mode: 'proxy' | 'direct';
  mirrorStatus: 'ok' | 'degraded' | 'unavailable' | 'unknown';
  mirrorAvailable: boolean;
  mirrorUpdatedAt?: string;
  mirrorDetail?: string;
  officialStatus: 'ok' | 'down' | 'unknown';
  officialLatencyMs?: number;
  officialDetail?: string;
  summary: string;
}

export interface AreaProductionRequest {
  area: AreaCatalogItem;
  startYear: number;
}

export interface BatchDownloadCallbacks {
  signal?: AbortSignal;
  onStep?: (areaId: string, message: string, completedYear?: boolean) => void;
  onEvent?: (areaId: string, event: import('../models/types').CapituloIvDownloadEvent) => Promise<void> | void;
}

let resourceCatalogEntry: { promise: Promise<CapivResourceCatalog>; expiresAt: number } | undefined;
let batchEndpointSupported: boolean | undefined;
let lastSourceMeta: { source?: string; mirrorUpdatedAt?: string } = {};

export function getLastDataSourceMeta(): { source?: string; mirrorUpdatedAt?: string } {
  return { ...lastSourceMeta };
}

export function invalidateResourceCatalog(): void {
  resourceCatalogEntry = undefined;
}

export function resetCapivSessionCache(): void {
  resourceCatalogEntry = undefined;
  batchEndpointSupported = undefined;
  lastSourceMeta = {};
}

function isValidAreaCatalogItem(value: unknown): value is AreaCatalogItem {
  if (!value || typeof value !== 'object') return false;
  const item = value as Partial<AreaCatalogItem>;
  return (
    typeof item.areaId === 'string' &&
    item.areaId.trim().length > 0 &&
    typeof item.areaName === 'string' &&
    item.areaName.trim().length > 0 &&
    typeof item.province === 'string' &&
    Array.isArray(item.companies) &&
    item.companies.every((company) => typeof company === 'string')
  );
}

function sanitizeCatalogItems(raw: unknown): AreaCatalogItem[] | null {
  if (!Array.isArray(raw)) return null;
  const valid = raw.filter(isValidAreaCatalogItem);
  return valid.length > 0 ? valid : null;
}

export function readCachedAreaCatalog(): CachedCatalog | null {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return null;
    const raw = window.localStorage.getItem(CATALOG_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<CachedCatalog>;
    const items = sanitizeCatalogItems(parsed?.items);
    const cachedAtValid = typeof parsed?.cachedAt === 'string' && !Number.isNaN(new Date(parsed.cachedAt).getTime());
    if (!items || !cachedAtValid) {
      window.localStorage.removeItem(CATALOG_STORAGE_KEY);
      return null;
    }
    return { items, cachedAt: parsed.cachedAt! };
  } catch {
    try {
      window.localStorage?.removeItem(CATALOG_STORAGE_KEY);
    } catch {
      // Ignore storage removal errors.
    }
    return null;
  }
}

function saveCachedAreaCatalog(items: AreaCatalogItem[]): void {
  try {
    if (typeof window === 'undefined' || !window.localStorage || items.length === 0) return;
    const payload: CachedCatalog = { items, cachedAt: new Date().toISOString() };
    window.localStorage.setItem(CATALOG_STORAGE_KEY, JSON.stringify(payload));
  } catch {
    // Storage quota or restricted iframe — never block.
  }
}

export async function checkServiceHealth(force = false, signal?: AbortSignal): Promise<ServiceHealth> {
  const checkedAt = new Date().toISOString();
  if (typeof navigator !== 'undefined' && navigator.onLine === false) {
    return {
      overall: 'offline',
      checkedAt,
      mode: isProxyConfigured() ? 'proxy' : 'direct',
      mirrorStatus: 'unavailable',
      mirrorAvailable: false,
      officialStatus: 'unknown',
      summary: 'Sin conexión a internet. Verificá tu red o VPN.',
    };
  }

  const healthUrl = healthProxyUrl(force);
  if (healthUrl) {
    try {
      const { response, data } = await fetchWithRetryAndRead(
        healthUrl,
        { attempts: 1, timeoutMs: 10_000, signal },
        async (res) => (res.ok ? res.json() : null),
      );
      if (response.ok && data && typeof data === 'object') {
        const mirrorAvailable = Boolean(data?.mirror?.available);
        const mirrorDegraded = Boolean(data?.mirror?.degraded);
        const mirrorStatus: ServiceHealth['mirrorStatus'] = !mirrorAvailable
          ? 'unavailable'
          : mirrorDegraded
            ? 'degraded'
            : 'ok';
        const mirrorUpdatedAt = typeof data?.mirror?.generatedAt === 'string'
          ? data.mirror.generatedAt
          : typeof data?.mirror?.catalogUpdatedAt === 'string'
            ? data.mirror.catalogUpdatedAt
            : undefined;
        const mirrorDetail = typeof data?.mirror?.detail === 'string' ? data.mirror.detail : undefined;
        const officialRaw = data?.officialSource?.status;
        const officialStatus: ServiceHealth['officialStatus'] =
          officialRaw === 'ok' ? 'ok' : officialRaw === 'down' ? 'down' : 'unknown';
        const officialLatencyMs = typeof data?.officialSource?.latencyMs === 'number'
          ? data.officialSource.latencyMs
          : undefined;
        const officialDetail = typeof data?.officialSource?.detail === 'string'
          ? data.officialSource.detail
          : undefined;

        if (officialStatus === 'ok') {
          return {
            overall: 'ok',
            checkedAt: data?.checkedAt || checkedAt,
            mode: 'proxy',
            mirrorStatus,
            mirrorAvailable,
            mirrorUpdatedAt,
            mirrorDetail,
            officialStatus,
            officialLatencyMs,
            summary: mirrorDegraded
              ? `Portal Capítulo IV activo; el espejo tuvo errores en la última sincronización${mirrorDetail ? ` (${mirrorDetail})` : ''}.`
              : mirrorAvailable
                ? 'Operativo · Espejo Quintana y catálogo oficial Capítulo IV activos.'
                : 'Operativo · Catálogo oficial Capítulo IV activo.',
          };
        }

        if (officialStatus === 'down' && mirrorAvailable) {
          return {
            overall: 'mirror_only',
            checkedAt: data?.checkedAt || checkedAt,
            mode: 'proxy',
            mirrorStatus,
            mirrorAvailable: true,
            mirrorUpdatedAt,
            mirrorDetail,
            officialStatus: 'down',
            officialLatencyMs,
            officialDetail,
            summary: mirrorDegraded
              ? 'Capítulo IV (datos.gob.ar) está caído y el espejo tuvo errores parciales; podés descargar datos cacheados.'
              : 'Capítulo IV (datos.gob.ar) está caído, pero podés descargar desde el espejo de Quintana.',
          };
        }

        return {
          overall: 'capiv_down',
          checkedAt: data?.checkedAt || checkedAt,
          mode: 'proxy',
          mirrorStatus,
          mirrorAvailable,
          mirrorUpdatedAt,
          mirrorDetail,
          officialStatus: 'down',
          officialLatencyMs,
          officialDetail,
          summary: 'Capítulo IV (datos.gob.ar) está caído y no hay espejo disponible en este momento.',
        };
      }

      // Legacy deployed proxy that does not implement ?health=1 returns 400 "Falta el parámetro url."
      if (response.status === 400) {
        return {
          overall: 'ok',
          checkedAt,
          mode: 'proxy',
          mirrorStatus: 'unknown',
          mirrorAvailable: false,
          officialStatus: 'unknown',
          summary: 'Proxy CapIV conectado (versión anterior sin diagnóstico detallado).',
        };
      }

      return {
        overall: 'proxy_down',
        checkedAt,
        mode: 'proxy',
        mirrorStatus: 'unavailable',
        mirrorAvailable: false,
        officialStatus: 'unknown',
        officialDetail: `Proxy HTTP ${response.status}`,
        summary: `El servicio de CapIV (Quintana) respondió HTTP ${response.status}.`,
      };
    } catch (error) {
      const detail = error instanceof Error ? error.message : String(error);
      return {
        overall: 'proxy_down',
        checkedAt,
        mode: 'proxy',
        mirrorStatus: 'unavailable',
        mirrorAvailable: false,
        officialStatus: 'unknown',
        officialDetail: detail,
        summary: 'El servicio de CapIV (Quintana) no responde en este momento.',
      };
    }
  }

  // Direct / localhost mode: check datos.gob.ar directly.
  const startedAt = Date.now();
  try {
    const { response } = await fetchWithRetryAndRead(
      `${API_ACTION_URL}/package_show?id=${DATASET_ID}`,
      { attempts: 1, timeoutMs: 8_000, signal },
      async (res) => {
        await res.text().catch(() => '');
        return null;
      },
    );
    const latencyMs = Date.now() - startedAt;
    if (response.ok) {
      return {
        overall: 'ok',
        checkedAt,
        mode: 'direct',
        mirrorStatus: 'unknown',
        mirrorAvailable: false,
        officialStatus: 'ok',
        officialLatencyMs: latencyMs,
        summary: `Conectado directo a Capítulo IV (${latencyMs} ms).`,
      };
    }
    return {
      overall: 'capiv_down',
      checkedAt,
      mode: 'direct',
      mirrorStatus: 'unknown',
      mirrorAvailable: false,
      officialStatus: 'down',
      officialLatencyMs: latencyMs,
      officialDetail: `HTTP ${response.status}`,
      summary: `Capítulo IV (datos.gob.ar) respondió HTTP ${response.status}.`,
    };
  } catch (error) {
    return {
      overall: 'capiv_down',
      checkedAt,
      mode: 'direct',
      mirrorStatus: 'unknown',
      mirrorAvailable: false,
      officialStatus: 'down',
      officialLatencyMs: Date.now() - startedAt,
      officialDetail: error instanceof Error ? error.message : String(error),
      summary: 'Capítulo IV (datos.gob.ar) no responde.',
    };
  }
}

export function discoverCapivResources(resources: CkanResource[]): CapivResourceCatalog {
  const csvResources = resources.filter((resource) => resource.format?.toUpperCase() === 'CSV');
  const wells = newestResource(csvResources.filter((resource) => normalize(resource.name) === 'capitulo iv pozos'));
  if (!wells) throw new Error('El catálogo oficial no publicó el recurso CSV "Capítulo IV - Pozos".');

  const candidatesByYear = new Map<number, CkanResource[]>();
  for (const resource of csvResources) {
    const normalizedName = normalize(resource.name);
    if (!normalizedName.includes('produccion de pozos de gas y petroleo')) continue;
    if (normalizedName.includes('ddjj abiertas y cerradas') || normalizedName.includes('no convencional')) continue;
    const match = normalizedName.match(/\b(20\d{2}|19\d{2})\b/);
    if (!match) continue;
    const year = Number(match[1]);
    const current = candidatesByYear.get(year) ?? [];
    current.push(resource);
    candidatesByYear.set(year, current);
  }

  const productionByYear: Record<number, CkanResource> = {};
  for (const [year, candidates] of candidatesByYear) {
    const selected = newestResource(candidates);
    if (selected) productionByYear[year] = selected;
  }
  return { wells, productionByYear };
}

async function loadResourceCatalog(signal?: AbortSignal): Promise<CapivResourceCatalog> {
  if (!resourceCatalogEntry || resourceCatalogEntry.expiresAt <= Date.now()) {
    const promise = (async () => {
      const { response, data } = await fetchWithRetryAndRead(
        resourceCatalogProxyUrl() ?? `${API_ACTION_URL}/package_show?id=${DATASET_ID}`,
        { attempts: 3, timeoutMs: 20_000, signal },
        async (res) => {
          captureResponseMeta(res);
          if (!res.ok) {
            const detail = (await res.text().catch(() => '')).trim();
            throw new CapivError({
              origin: res.headers.get('x-capiv-error-source') === 'capiv-proxy' ? 'capiv_proxy' : 'capiv_official',
              title: 'No se pudo consultar el índice oficial de Capítulo IV',
              detail: detail || 'El portal oficial devolvió un error al listar los archivos anuales.',
              technical: `HTTP ${res.status}${detail ? `: ${detail}` : ''}`,
              httpStatus: res.status,
              retryable: false,
            });
          }
          return res.json();
        },
      );
      captureResponseMeta(response);
      if (!data?.success || !Array.isArray(data.result?.resources)) {
        throw new CapivError({
          origin: 'capiv_official',
          title: 'Respuesta inválida de Capítulo IV',
          detail: 'El catálogo oficial devolvió un formato inesperado.',
          technical: 'CKAN package_show missing result.resources',
          retryable: true,
        });
      }
      return discoverCapivResources(data.result.resources as CkanResource[]);
    })().catch((error) => {
      resourceCatalogEntry = undefined;
      throw error;
    });
    resourceCatalogEntry = { promise, expiresAt: Date.now() + RESOURCE_CATALOG_TTL_MS };
  }
  return resourceCatalogEntry.promise;
}

async function streamResourceCsv(
  resource: CkanResource,
  onRecord: (record: Record<string, string>) => void,
  options: { signal?: AbortSignal; filterAreaIds?: Set<string> } = {},
): Promise<number> {
  const filterAreaIds = options.filterAreaIds;

  const { data: rowCount } = await fetchWithRetryAndRead(
    resource.url,
    { attempts: 3, timeoutMs: CSV_STREAM_TIMEOUT_MS, signal: options.signal },
    async (response, attemptSignal) => {
      captureResponseMeta(response);
      if (!response.ok) {
        throw new CapivError({
          origin: 'capiv_official',
          title: `No se pudo descargar ${resource.name}`,
          detail: 'Capítulo IV devolvió un error al descargar el archivo CSV.',
          technical: `HTTP ${response.status} (${resource.url})`,
          httpStatus: response.status,
          retryable: false,
        });
      }

      if (!response.body) {
        const records = parseCsv(await response.text());
        for (const record of records) {
          throwIfCancelled(attemptSignal);
          if (filterAreaIds) {
            const id = text(record, 'idareapermisoconcesion', 'cod_area');
            if (!filterAreaIds.has(id)) continue;
          }
          onRecord(record);
        }
        return records.length;
      }

      const reader = response.body.getReader();
      const onAbort = () => {
        void reader.cancel().catch(() => undefined);
      };
      attemptSignal?.addEventListener('abort', onAbort, { once: true });

      const decoder = new TextDecoder('utf-8');
      let pending = '';
      let headers: string[] | null = null;
      let areaColIndex = -1;
      let altAreaColIndex = -1;
      let count = 0;

      const initHeaders = (line: string) => {
        headers = parseCsvLine(line).map((h, index) => (index === 0 ? h.replace(/^\uFEFF/, '') : h));
        areaColIndex = headers.indexOf('idareapermisoconcesion');
        altAreaColIndex = headers.indexOf('cod_area');
      };

      const processLine = (line: string) => {
        if (!headers) {
          initHeaders(line);
          return;
        }
        count++;
        const cols = parseCsvLine(line);
        if (filterAreaIds && (areaColIndex >= 0 || altAreaColIndex >= 0)) {
          const primary = areaColIndex >= 0 ? (cols[areaColIndex] ?? '').trim() : '';
          const areaId = primary || (altAreaColIndex >= 0 ? (cols[altAreaColIndex] ?? '').trim() : '');
          if (!filterAreaIds.has(areaId)) return;
        }
        const record: Record<string, string> = {};
        for (let i = 0; i < headers.length; i++) {
          record[headers[i]] = cols[i] ?? '';
        }
        onRecord(record);
      };

      try {
        while (true) {
          if (attemptSignal?.aborted) {
            await reader.cancel().catch(() => undefined);
            throw Object.assign(new Error('Stream aborted'), { name: 'AbortError' });
          }
          const { done, value } = await reader.read();
          if (attemptSignal?.aborted) {
            throw Object.assign(new Error('Stream aborted'), { name: 'AbortError' });
          }
          pending += decoder.decode(value, { stream: !done });
          const lines = pending.split(/\r?\n/);
          pending = lines.pop() ?? '';

          for (const line of lines) {
            if (!line) continue;
            processLine(line);
          }

          if (done) break;
        }

        if (pending.trim()) {
          processLine(pending);
        }
        return count;
      } finally {
        attemptSignal?.removeEventListener('abort', onAbort);
      }
    },
  );

  return rowCount;
}

async function loadAreaProductionResource(
  resource: CkanResource,
  areaId: string,
  onRecord: (record: Record<string, string>) => void,
  signal?: AbortSignal,
): Promise<number> {
  const filteredUrl = filteredProductionProxyUrl(resource.url, areaId);
  if (!filteredUrl) {
    return streamResourceCsv(resource, onRecord, { signal, filterAreaIds: new Set([areaId]) });
  }

  const { data: payload } = await fetchWithRetryAndRead(
    filteredUrl,
    { attempts: 3, timeoutMs: 45_000, signal },
    async (response) => {
      captureResponseMeta(response);
      if (!response.ok) {
        const detail = (await response.text().catch(() => '')).trim();
        throw new CapivError({
          origin: response.headers.get('x-capiv-error-source') === 'capiv-official' ? 'capiv_official' : 'capiv_proxy',
          title: `No se pudo descargar ${resource.name}`,
          detail: detail || `El servicio respondió HTTP ${response.status}.`,
          technical: `HTTP ${response.status}: ${detail}`,
          httpStatus: response.status,
          retryable: false,
        });
      }
      return response.json();
    },
  );
  if (!payload || !Number.isFinite(payload.scannedRows) || !Array.isArray(payload.records)) {
    throw new CapivError({
      origin: 'capiv_proxy',
      title: 'Respuesta inválida del servicio de datos',
      detail: `El servicio devolvió datos incompletos para ${resource.name}.`,
      technical: `Malformed JSON payload for ${resource.name}`,
      retryable: true,
    });
  }
  for (const record of payload.records) {
    if (record && typeof record === 'object') onRecord(record as Record<string, string>);
  }
  return payload.scannedRows as number;
}

function captureResponseMeta(response: Response): void {
  const source = response.headers.get('x-capiv-data-source') || undefined;
  const mirrorUpdatedAt = response.headers.get('x-capiv-mirror-updated') || undefined;
  if (source || mirrorUpdatedAt) {
    lastSourceMeta = {
      source: source ?? lastSourceMeta.source,
      mirrorUpdatedAt: mirrorUpdatedAt ?? lastSourceMeta.mirrorUpdatedAt,
    };
  }
}

function text(record: Record<string, string>, ...keys: string[]): string {
  for (const key of keys) {
    const value = record[key];
    if (value !== undefined && value !== null && String(value).trim() !== '') {
      return String(value).trim();
    }
  }
  return '';
}

function numberValue(record: Record<string, string>, ...keys: string[]): number {
  const raw = text(record, ...keys).replace(',', '.');
  const parsed = Number(raw);
  return Number.isFinite(parsed) ? parsed : 0;
}

export async function fetchAreaCatalog(
  onProgress?: (progress: CatalogLoadProgress) => void,
  signal?: AbortSignal,
): Promise<AreaCatalogItem[]> {
  onProgress?.({ step: 1, message: 'Conectando con el servicio seguro de CapIV' });
  const optimizedCatalogUrl = catalogProxyUrl();
  if (optimizedCatalogUrl) {
    const { data: rawCatalog } = await fetchWithRetryAndRead(
      optimizedCatalogUrl,
      { attempts: 3, timeoutMs: 25_000, signal },
      async (response) => {
        captureResponseMeta(response);
        if (!response.ok) {
          const body = (await response.text().catch(() => '')).trim();
          throw new CapivError({
            origin: response.headers.get('x-capiv-error-source') === 'capiv-official' ? 'capiv_official' : 'capiv_proxy',
            title: 'No se pudo cargar el catálogo de áreas',
            detail: body || `El servicio respondió HTTP ${response.status}.`,
            technical: `HTTP ${response.status}: ${body}`,
            httpStatus: response.status,
            retryable: false,
          });
        }
        onProgress?.({ step: 2, message: 'Respuesta recibida; leyendo la lista de áreas' });
        return response.json();
      },
    );
    const catalog = sanitizeCatalogItems(rawCatalog);
    if (!catalog) {
      throw new CapivError({
        origin: 'capiv_proxy',
        title: 'Catálogo inválido',
        detail: 'El servicio de CapIV devolvió un catálogo vacío o con formato inesperado.',
        technical: 'Expected valid AreaCatalogItem[] from ?catalog=1',
        retryable: true,
      });
    }
    onProgress?.({ step: 3, message: 'Validando nombres, provincias y empresas' });
    saveCachedAreaCatalog(catalog);
    return catalog;
  }

  onProgress?.({ step: 1, message: 'Consultando los recursos oficiales disponibles' });
  const resources = await loadResourceCatalog(signal);
  const byArea = new Map<string, AreaCatalogItem>();
  onProgress?.({ step: 2, message: 'Leyendo el padrón oficial de pozos y áreas' });
  await streamResourceCsv(resources.wells, (record) => {
    const areaId = text(record, 'cod_area', 'idareapermisoconcesion');
    const areaName = text(record, 'area', 'areapermisoconcesion');
    if (!areaId || !areaName) return;

    const existing = byArea.get(areaId);
    const company = text(record, 'empresa');
    if (existing) {
      if (company && !existing.companies.includes(company)) existing.companies.push(company);
      return;
    }

    byArea.set(areaId, {
      province: text(record, 'provincia') || 'Sin provincia',
      areaId,
      areaName,
      basin: text(record, 'cuenca'),
      companies: company ? [company] : [],
    });
  }, { signal });

  onProgress?.({ step: 3, message: 'Ordenando áreas, provincias y empresas' });
  const sorted = [...byArea.values()].sort((a, b) =>
    `${a.province}|${a.areaName}`.localeCompare(`${b.province}|${b.areaName}`, 'es'),
  );
  saveCachedAreaCatalog(sorted);
  return sorted;
}

export function productionSourceForArea(areaId: string, year: number): AreaProductionSource {
  if (year === 2021 && areaId === 'EPMD') {
    return {
      sourceAreaId: 'EPN',
      siglaPattern: /\.Md/i,
      note: 'El recurso oficial 2021 usa el código legado EPN; se recupera la porción Mendoza por sigla de pozo.',
    };
  }
  if (year === 2021 && areaId === 'EPNQ') {
    return {
      sourceAreaId: 'EPN',
      siglaPattern: /\.Nq\./i,
      note: 'El recurso oficial 2021 usa el código legado EPN; se recupera la porción Neuquén por sigla de pozo.',
    };
  }
  return { sourceAreaId: areaId };
}

export function normalizeProductionRecord(
  record: Record<string, string>,
  areaId: string,
  areaName: string,
  source: AreaProductionSource,
): ProductionRecord | null {
  const recordAreaId = text(record, 'idareapermisoconcesion', 'cod_area');
  if (recordAreaId !== source.sourceAreaId) return null;
  const wellName = text(record, 'sigla');
  if (source.siglaPattern && !source.siglaPattern.test(wellName)) return null;

  const year = numberValue(record, 'anio');
  const month = numberValue(record, 'mes');
  if (!Number.isInteger(year) || !Number.isInteger(month)) return null;

  return {
    areaId,
    areaName,
    wellId: text(record, 'idpozo'),
    wellName,
    year,
    month,
    oil: numberValue(record, 'prod_pet', 'prod_petroleo', 'petroleo'),
    gas: numberValue(record, 'prod_gas', 'gas'),
    water: numberValue(record, 'prod_agua', 'agua'),
    waterInjection: numberValue(record, 'iny_agua', 'agua_iny', 'inyeccion_agua'),
    gasInjection: numberValue(record, 'iny_gas', 'gas_iny', 'inyeccion_gas'),
    raw: {},
  };
}

export async function fetchAreaProduction(
  area: AreaCatalogItem,
  startYear: number,
  onStep?: (message: string) => void,
  onEvent?: CapituloIvDownloadEventHandler,
  signal?: AbortSignal,
): Promise<ProductionRecord[]> {
  const result = await fetchAreasProduction([{ area, startYear }], {
    signal,
    onStep: (_areaId, message) => onStep?.(message),
    onEvent: (_areaId, event) => onEvent?.(event),
  });
  return result.get(area.areaId) ?? [];
}

/**
 * Fetches production records for one or more areas using the fastest strategy available:
 * 1. Proxy batch endpoint (?production=1&areaId=...&years=...) with parallel area requests.
 * 2. Automatic fallback to concurrent per-year proxy requests (?url=...&areaId=...) if the
 *    deployed proxy does not yet support ?production=1.
 * 3. Direct / localhost mode: streams each annual CSV ONCE and demuxes rows to all requested areas.
 */
export async function fetchAreasProduction(
  requests: AreaProductionRequest[],
  callbacks: BatchDownloadCallbacks = {},
): Promise<Map<string, ProductionRecord[]>> {
  const { signal, onStep, onEvent } = callbacks;
  throwIfCancelled(signal);

  const currentYear = new Date().getFullYear();
  const recordsByArea = new Map<string, ProductionRecord[]>();
  const seenByArea = new Map<string, Set<string>>();

  for (const req of requests) {
    recordsByArea.set(req.area.areaId, []);
    seenByArea.set(req.area.areaId, new Set());
  }

  if (requests.length === 0) return recordsByArea;

  const pushAreaYearRecords = async (
    req: AreaProductionRequest,
    year: number,
    rawRows: Record<string, string>[],
    scannedRows: number,
  ) => {
    const source = productionSourceForArea(req.area.areaId, year);
    const seen = seenByArea.get(req.area.areaId)!;
    const areaRecords = recordsByArea.get(req.area.areaId)!;
    const matchedRows: ProductionRecord[] = [];
    for (const row of rawRows) {
      const normalized = normalizeProductionRecord(row, req.area.areaId, req.area.areaName, source);
      if (!normalized) continue;
      const key = `${normalized.wellName}|${normalized.wellId}|${normalized.year}|${normalized.month}`;
      if (seen.has(key)) continue;
      seen.add(key);
      areaRecords.push(normalized);
      matchedRows.push(normalized);
    }
    onStep?.(
      req.area.areaId,
      `Descargado Capítulo IV ${req.area.areaId} ${year}: ${matchedRows.length} de ${scannedRows} filas`,
      true,
    );
    await onEvent?.(req.area.areaId, {
      type: 'resource_completed',
      areaId: req.area.areaId,
      source: 'capitulo-iv',
      year,
      scannedRows,
      matchedRows: matchedRows.length,
      records: matchedRows,
    });
  };

  // Strategy 1: Proxy batch endpoint (?production=1&areaId=...&years=...)
  if (isProxyConfigured() && batchEndpointSupported !== false) {
    const usedBatch = await tryProxyBatchDownload(requests, currentYear, pushAreaYearRecords, callbacks);
    if (usedBatch) {
      return finalizeAreaRecords(requests, recordsByArea, onEvent);
    }
  }

  // Strategy 2 (Proxy fallback) & Strategy 3 (Direct single-pass streaming):
  const resources = await loadResourceCatalog(signal);

  if (isProxyConfigured()) {
    interface ProxyYearTask {
      sourceAreaId: string;
      year: number;
      resource: CkanResource;
      consumers: AreaProductionRequest[];
    }
    const taskMap = new Map<string, ProxyYearTask>();
    for (const req of requests) {
      for (let year = req.startYear; year <= currentYear; year++) {
        const resource = resources.productionByYear[year];
        if (!resource) {
          onStep?.(req.area.areaId, `Sin recurso anual publicado para ${year}; se continúa con el siguiente año`, true);
          continue;
        }
        const source = productionSourceForArea(req.area.areaId, year);
        if (source.note) onStep?.(req.area.areaId, `${req.area.areaId} ${year}: ${source.note}`);
        const taskKey = `${source.sourceAreaId}|${year}`;
        const existing = taskMap.get(taskKey);
        if (existing) existing.consumers.push(req);
        else taskMap.set(taskKey, { sourceAreaId: source.sourceAreaId, year, resource, consumers: [req] });
      }
    }

    const tasks = [...taskMap.values()];
    await mapWithConcurrency(tasks, PROXY_YEAR_CONCURRENCY, async (task) => {
      throwIfCancelled(signal);
      for (const consumer of task.consumers) {
        onStep?.(consumer.area.areaId, `Descargando Capítulo IV ${consumer.area.areaId} ${task.year}`);
        await onEvent?.(consumer.area.areaId, {
          type: 'resource_started',
          areaId: consumer.area.areaId,
          source: 'capitulo-iv',
          year: task.year,
        });
      }
      const rawRows: Record<string, string>[] = [];
      const scannedRows = await loadAreaProductionResource(
        task.resource,
        task.sourceAreaId,
        (row) => rawRows.push(row),
        signal,
      );
      for (const consumer of task.consumers) {
        await pushAreaYearRecords(consumer, task.year, rawRows, scannedRows);
      }
    });
  } else {
    // Direct / localhost mode: stream each annual CSV ONCE and demux to all matching areas.
    const minStartYear = Math.min(...requests.map((r) => r.startYear));
    for (let year = minStartYear; year <= currentYear; year++) {
      throwIfCancelled(signal);
      const yearConsumers = requests.filter((r) => r.startYear <= year);
      if (yearConsumers.length === 0) continue;
      const resource = resources.productionByYear[year];
      if (!resource) {
        for (const consumer of yearConsumers) {
          onStep?.(consumer.area.areaId, `Sin recurso anual publicado para ${year}; se continúa con el siguiente año`, true);
        }
        continue;
      }

      const consumersBySourceArea = new Map<string, AreaProductionRequest[]>();
      const rawBySourceArea = new Map<string, Record<string, string>[]>();
      for (const consumer of yearConsumers) {
        const source = productionSourceForArea(consumer.area.areaId, year);
        if (source.note) onStep?.(consumer.area.areaId, `${consumer.area.areaId} ${year}: ${source.note}`);
        onStep?.(consumer.area.areaId, `Descargando Capítulo IV ${consumer.area.areaId} ${year}`);
        await onEvent?.(consumer.area.areaId, {
          type: 'resource_started',
          areaId: consumer.area.areaId,
          source: 'capitulo-iv',
          year,
        });
        const list = consumersBySourceArea.get(source.sourceAreaId) ?? [];
        list.push(consumer);
        consumersBySourceArea.set(source.sourceAreaId, list);
        if (!rawBySourceArea.has(source.sourceAreaId)) rawBySourceArea.set(source.sourceAreaId, []);
      }

      const filterAreaIds = new Set(consumersBySourceArea.keys());
      const scannedRows = await streamResourceCsv(
        resource,
        (row) => {
          const sourceAreaId = text(row, 'idareapermisoconcesion', 'cod_area');
          rawBySourceArea.get(sourceAreaId)?.push(row);
        },
        { signal, filterAreaIds },
      );

      for (const [sourceAreaId, consumers] of consumersBySourceArea) {
        const rawRows = rawBySourceArea.get(sourceAreaId) ?? [];
        for (const consumer of consumers) {
          await pushAreaYearRecords(consumer, year, rawRows, scannedRows);
        }
      }
    }
  }

  return finalizeAreaRecords(requests, recordsByArea, onEvent);
}

async function tryProxyBatchDownload(
  requests: AreaProductionRequest[],
  currentYear: number,
  pushAreaYearRecords: (
    req: AreaProductionRequest,
    year: number,
    rawRows: Record<string, string>[],
    scannedRows: number,
  ) => Promise<void>,
  callbacks: BatchDownloadCallbacks,
): Promise<boolean> {
  interface SourceBatchGroup {
    sourceAreaId: string;
    years: Set<number>;
    consumersByYear: Map<number, AreaProductionRequest[]>;
  }
  const groups = new Map<string, SourceBatchGroup>();

  for (const req of requests) {
    for (let year = req.startYear; year <= currentYear; year++) {
      const source = productionSourceForArea(req.area.areaId, year);
      let group = groups.get(source.sourceAreaId);
      if (!group) {
        group = { sourceAreaId: source.sourceAreaId, years: new Set(), consumersByYear: new Map() };
        groups.set(source.sourceAreaId, group);
      }
      group.years.add(year);
      const list = group.consumersByYear.get(year) ?? [];
      list.push(req);
      group.consumersByYear.set(year, list);
    }
  }

  const groupList = [...groups.values()];
  if (groupList.length === 0) return true;

  // Probe the first group to confirm the deployed proxy supports ?production=1.
  const firstGroup = groupList[0];
  const firstResult = await fetchSingleBatchGroup(firstGroup, callbacks.signal);
  if (firstResult === 'unsupported') {
    batchEndpointSupported = false;
    return false;
  }
  batchEndpointSupported = true;

  await deliverBatchGroup(firstGroup, firstResult, pushAreaYearRecords, callbacks);

  const rest = groupList.slice(1);
  if (rest.length > 0) {
    await mapWithConcurrency(rest, PROXY_AREA_CONCURRENCY, async (group) => {
      throwIfCancelled(callbacks.signal);
      const payload = await fetchSingleBatchGroup(group, callbacks.signal);
      if (payload === 'unsupported') {
        throw new CapivError({
          origin: 'capiv_proxy',
          title: 'Error inesperado en descarga por lote',
          detail: 'El servicio proxy devolvió 400 al consultar años en lote.',
          technical: `Batch unsupported mid-flight for ${group.sourceAreaId}`,
          retryable: true,
        });
      }
      await deliverBatchGroup(group, payload, pushAreaYearRecords, callbacks);
    });
  }

  return true;
}

interface ProxyBatchYearEntry {
  scannedRows?: number;
  records?: Record<string, string>[];
  missingYear?: boolean;
}

interface ProxyBatchPayload {
  areaId: string;
  source?: string;
  years: Record<string, ProxyBatchYearEntry>;
}

async function fetchSingleBatchGroup(
  group: { sourceAreaId: string; years: Set<number> },
  signal?: AbortSignal,
): Promise<ProxyBatchPayload | 'unsupported'> {
  const url = batchProductionProxyUrl(group.sourceAreaId, [...group.years]);
  if (!url) return 'unsupported';

  const { data } = await fetchWithRetryAndRead<ProxyBatchPayload | 'unsupported'>(
    url,
    { attempts: 3, timeoutMs: BATCH_REQUEST_TIMEOUT_MS, signal },
    async (response) => {
      captureResponseMeta(response);
      if (response.status === 400) {
        const body = (await response.text().catch(() => '')).trim();
        if (/falta el par[aá]metro url/i.test(body)) return 'unsupported';
        throw new CapivError({
          origin: 'capiv_proxy',
          title: 'Parámetros de consulta inválidos',
          detail: body || 'El servicio rechazó la consulta.',
          technical: `HTTP 400: ${body}`,
          httpStatus: 400,
          retryable: false,
        });
      }
      if (!response.ok) {
        const body = (await response.text().catch(() => '')).trim();
        throw new CapivError({
          origin: response.headers.get('x-capiv-error-source') === 'capiv-official' ? 'capiv_official' : 'capiv_proxy',
          title: `No se pudo descargar producción de ${group.sourceAreaId}`,
          detail: body || `El servicio respondió HTTP ${response.status}.`,
          technical: `HTTP ${response.status}: ${body}`,
          httpStatus: response.status,
          retryable: false,
        });
      }
      const payload = (await response.json()) as Partial<ProxyBatchPayload>;
      validateBatchPayload(payload, group.sourceAreaId, group.years);
      return payload as ProxyBatchPayload;
    },
  );
  return data;
}

function validateBatchPayload(
  payload: Partial<ProxyBatchPayload> | null | undefined,
  expectedAreaId: string,
  expectedYears: Set<number>,
): asserts payload is ProxyBatchPayload {
  if (!payload || payload.areaId !== expectedAreaId || !payload.years || typeof payload.years !== 'object') {
    throw new CapivError({
      origin: 'capiv_proxy',
      title: `Respuesta incompleta del servicio para ${expectedAreaId}`,
      detail: 'El servicio de datos devolvió un lote con formato inesperado. Reintentá la descarga.',
      technical: `Invalid batch envelope for ${expectedAreaId}`,
      retryable: true,
    });
  }

  for (const year of expectedYears) {
    const entry = payload.years[String(year)];
    if (!entry || typeof entry !== 'object') {
      throw new CapivError({
        origin: 'capiv_proxy',
        title: `Falta el año ${year} en la respuesta de ${expectedAreaId}`,
        detail: 'El servicio devolvió una respuesta incompleta. Para evitar datos faltantes, se detuvo la descarga.',
        technical: `Missing year ${year} in batch response for ${expectedAreaId}`,
        retryable: true,
      });
    }
    if (entry.missingYear === true) continue;
    if (!Number.isFinite(entry.scannedRows) || (entry.scannedRows ?? -1) < 0 || !Array.isArray(entry.records)) {
      throw new CapivError({
        origin: 'capiv_proxy',
        title: `Datos inválidos para ${expectedAreaId} (${year})`,
        detail: 'El servicio devolvió registros con formato inválido. Reintentá la descarga.',
        technical: `Invalid year payload for ${expectedAreaId}/${year}`,
        retryable: true,
      });
    }
  }
}

async function deliverBatchGroup(
  group: { sourceAreaId: string; years: Set<number>; consumersByYear: Map<number, AreaProductionRequest[]> },
  payload: ProxyBatchPayload,
  pushAreaYearRecords: (
    req: AreaProductionRequest,
    year: number,
    rawRows: Record<string, string>[],
    scannedRows: number,
  ) => Promise<void>,
  callbacks: BatchDownloadCallbacks,
): Promise<void> {
  const sortedYears = [...group.years].sort((a, b) => a - b);
  for (const year of sortedYears) {
    const yearData = payload.years[String(year)];
    const consumers = group.consumersByYear.get(year) ?? [];
    for (const consumer of consumers) {
      const source = productionSourceForArea(consumer.area.areaId, year);
      if (source.note) callbacks.onStep?.(consumer.area.areaId, `${consumer.area.areaId} ${year}: ${source.note}`);
      if (yearData.missingYear === true) {
        callbacks.onStep?.(consumer.area.areaId, `Sin recurso anual publicado para ${year}; se continúa con el siguiente año`, true);
        continue;
      }
      await pushAreaYearRecords(
        consumer,
        year,
        yearData.records!,
        yearData.scannedRows!,
      );
    }
  }
}

async function finalizeAreaRecords(
  requests: AreaProductionRequest[],
  recordsByArea: Map<string, ProductionRecord[]>,
  onEvent?: BatchDownloadCallbacks['onEvent'],
): Promise<Map<string, ProductionRecord[]>> {
  for (const req of requests) {
    const sorted = (recordsByArea.get(req.area.areaId) ?? []).sort(
      (a, b) => a.year - b.year || a.month - b.month || a.wellName.localeCompare(b.wellName),
    );
    recordsByArea.set(req.area.areaId, sorted);
    await onEvent?.(req.area.areaId, { type: 'completed', areaId: req.area.areaId, records: sorted });
  }
  return recordsByArea;
}

async function mapWithConcurrency<T>(
  items: T[],
  concurrency: number,
  worker: (item: T, index: number) => Promise<void>,
): Promise<void> {
  let nextIndex = 0;
  let firstError: unknown;
  const workerCount = Math.max(1, Math.min(concurrency, items.length));
  await Promise.allSettled(
    Array.from({ length: workerCount }, async () => {
      while (nextIndex < items.length && firstError === undefined) {
        const current = nextIndex++;
        try {
          await worker(items[current], current);
        } catch (error) {
          if (firstError === undefined) firstError = error;
          return;
        }
      }
    }),
  );
  if (firstError !== undefined) throw firstError;
}

export function countProductionResources(startYear: number): number {
  const currentYear = new Date().getFullYear();
  return Math.max(0, currentYear - Math.max(2006, startYear) + 1);
}

function newestResource(resources: CkanResource[]): CkanResource | undefined {
  return [...resources].sort((a, b) => (b.last_modified ?? '').localeCompare(a.last_modified ?? ''))[0];
}

function normalize(value: string): string {
  return value
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[–—]/g, '-')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function aggregateMonthly(records: ProductionRecord[], startYear: number): MonthlyAggregate[] {
  const byMonth = new Map<string, ProductionRecord[]>();
  for (const record of records) {
    const key = `${record.year}-${String(record.month).padStart(2, '0')}`;
    const monthRecords = byMonth.get(key);
    if (monthRecords) monthRecords.push(record);
    else byMonth.set(key, [record]);
  }

  const publishedKeys = [...byMonth.keys()].sort();
  const lastKey = publishedKeys[publishedKeys.length - 1];
  if (!lastKey) return [];

  const [lastYear, lastMonth] = lastKey.split('-').map(Number);
  const firstKey = publishedKeys[0];
  const output: MonthlyAggregate[] = [];

  let year = startYear;
  let month = 1;
  while (year < lastYear || (year === lastYear && month <= lastMonth)) {
    const key = `${year}-${String(month).padStart(2, '0')}`;
    const rows = byMonth.get(key) ?? [];
    const missing = rows.length === 0;
    const oilWells = new Set(rows.filter((r) => r.oil > 0).map((r) => r.wellName || r.wellId));
    const gasWells = new Set(rows.filter((r) => r.gas > 0).map((r) => r.wellName || r.wellId));
    const injectorWells = new Set(rows.filter((r) => r.waterInjection > 0).map((r) => r.wellName || r.wellId));
    const gasInjectorWells = new Set(rows.filter((r) => r.gasInjection > 0).map((r) => r.wellName || r.wellId));

    const oil = sum(rows, 'oil');
    const water = sum(rows, 'water');
    output.push({
      date: `${year}-${String(month).padStart(2, '0')}-01`,
      year,
      month,
      oil,
      gas: sum(rows, 'gas'),
      water,
      gross: oil + water,
      waterInjection: sum(rows, 'waterInjection'),
      gasInjection: sum(rows, 'gasInjection'),
      oilWells: oilWells.size,
      gasWells: gasWells.size,
      injectorWells: injectorWells.size,
      gasInjectorWells: gasInjectorWells.size,
      missing,
      missingKind: !missing ? 'none' : key < firstKey ? 'leading' : 'middle',
    });

    if (month === 12) {
      year++;
      month = 1;
    } else {
      month++;
    }
  }

  return output;
}

function sum(rows: ProductionRecord[], key: 'oil' | 'gas' | 'water' | 'waterInjection' | 'gasInjection'): number {
  return rows.reduce((total, row) => total + row[key], 0);
}
