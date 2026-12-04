const { app } = require('@azure/functions');
const { BlobServiceClient } = require('@azure/storage-blob');
const { parse } = require('csv-parse');
const { Readable } = require('node:stream');

const ALLOWED_HOSTS = new Set(['datos.gob.ar', 'datos.energia.gob.ar']);
const ALLOWED_ORIGINS = new Set([
  'https://jleal-quintana.github.io',
  'https://localhost:3002',
]);
const DATASET_URL = 'https://datos.gob.ar/api/3/action/package_show?id=energia-produccion-petroleo-gas-por-pozo-capitulo-iv';
const PRODUCTION_CONTAINER = 'production-cache';
const CACHE_TTL_MS = 15 * 60 * 1000;
const HEALTH_CACHE_TTL_MS = 2 * 60 * 1000;
const RESOURCES_MIRROR_MAX_AGE_MS = 18 * 60 * 60 * 1000;
const METADATA_TIMEOUT_MS = 12_000;
const CSV_TIMEOUT_MS = 40_000;
const BLOB_TIMEOUT_MS = 20_000;
const HEALTH_TIMEOUT_MS = 5_000;
const MAX_PRODUCTION_CACHE_ENTRIES = 200;
const BATCH_YEAR_CONCURRENCY = 6;

let catalogCache;
let datasetCache;
let healthCache;
const yearMarkerCache = new Map();
const productionCache = new Map();
let productionContainerPromise;

// Annual production files can exceed 200 MB. Azure Functions must explicitly
// enable HTTP streaming or the runtime buffers/cuts large upstream responses.
app.setup({ enableHttpStream: true });

app.http('proxy', {
  methods: ['GET', 'OPTIONS'],
  authLevel: 'anonymous',
  route: 'proxy',
  handler: async (request) => {
    const origin = request.headers.get('origin') || '';
    const corsOrigin = ALLOWED_ORIGINS.has(origin) ? origin : 'https://jleal-quintana.github.io';
    const corsHeaders = {
      'access-control-allow-origin': corsOrigin,
      'access-control-allow-methods': 'GET, OPTIONS',
      'access-control-allow-headers': 'Content-Type',
      'access-control-expose-headers': 'x-capiv-error-source, x-capiv-data-source, x-capiv-mirror-updated',
      'vary': 'Origin',
    };

    if (request.method === 'OPTIONS') return { status: 204, headers: corsHeaders };

    if (request.query.get('health') === '1') {
      try {
        const force = request.query.get('refresh') === '1';
        const health = await checkHealth(force);
        return {
          status: 200,
          headers: {
            ...corsHeaders,
            'content-type': 'application/json; charset=utf-8',
            'cache-control': 'no-cache',
          },
          jsonBody: health,
        };
      } catch (error) {
        return {
          status: 500,
          headers: { ...corsHeaders, 'x-capiv-error-source': 'capiv-proxy' },
          body: `No se pudo verificar el estado del servicio: ${error.message}`,
        };
      }
    }

    if (request.query.get('catalog') === '1') {
      try {
        const { value: catalog, source, updatedAt } = await buildAreaCatalog();
        const extraHeaders = { 'x-capiv-data-source': source };
        if (updatedAt) extraHeaders['x-capiv-mirror-updated'] = updatedAt;
        return {
          status: 200,
          headers: {
            ...corsHeaders,
            ...extraHeaders,
            'content-type': 'application/json; charset=utf-8',
            'cache-control': 'public, max-age=900',
          },
          jsonBody: catalog,
        };
      } catch (error) {
        return {
          status: 502,
          headers: { ...corsHeaders, 'x-capiv-error-source': errorSource(error) },
          body: `No se pudo preparar el catálogo: ${error.message}`,
        };
      }
    }

    if (request.query.get('resources') === '1') {
      try {
        const { value: dataset, source, updatedAt } = await loadDataset();
        const extraHeaders = { 'x-capiv-data-source': source };
        if (updatedAt) extraHeaders['x-capiv-mirror-updated'] = updatedAt;
        return {
          status: 200,
          headers: {
            ...corsHeaders,
            ...extraHeaders,
            'content-type': 'application/json; charset=utf-8',
            'cache-control': 'public, max-age=900',
          },
          jsonBody: dataset,
        };
      } catch (error) {
        return {
          status: 502,
          headers: { ...corsHeaders, 'x-capiv-error-source': errorSource(error) },
          body: `No se pudo consultar el índice oficial: ${error.message}`,
        };
      }
    }

    if (request.query.get('production') === '1') {
      let areaId;
      let years;
      try {
        areaId = validateAreaId(request.query.get('areaId') || '');
        years = parseYearsParam(request.query.get('years') || '');
      } catch (error) {
        return {
          status: 400,
          headers: { ...corsHeaders, 'x-capiv-error-source': 'capiv-validation' },
          body: error.message,
        };
      }

      try {
        const batch = await fetchAreaProductionBatch(areaId, years);
        return {
          status: 200,
          headers: {
            ...corsHeaders,
            'x-capiv-data-source': batch.source,
            'content-type': 'application/json; charset=utf-8',
            'cache-control': 'public, max-age=900',
          },
          jsonBody: batch,
        };
      } catch (error) {
        return {
          status: 502,
          headers: { ...corsHeaders, 'x-capiv-error-source': errorSource(error) },
          body: `No se pudo obtener la producción de ${areaId}: ${error.message}`,
        };
      }
    }

    const rawUrl = request.query.get('url');
    if (!rawUrl) {
      return {
        status: 400,
        headers: { ...corsHeaders, 'x-capiv-error-source': 'capiv-validation' },
        body: 'Falta el parámetro url.',
      };
    }

    let target;
    try {
      target = validateTarget(rawUrl);
    } catch (error) {
      return {
        status: 400,
        headers: { ...corsHeaders, 'x-capiv-error-source': 'capiv-validation' },
        body: error.message,
      };
    }

    try {
      const areaId = request.query.get('areaId');
      if (areaId) {
        const validatedArea = validateAreaId(areaId);
        const canonicalYear = await resolveCanonicalAnnualYear(target);
        const filtered = await filterProductionByArea(target, validatedArea, canonicalYear);
        return {
          status: 200,
          headers: {
            ...corsHeaders,
            'x-capiv-data-source': filtered.source || 'mirror',
            'content-type': 'application/json; charset=utf-8',
            'cache-control': 'public, max-age=900',
          },
          jsonBody: { scannedRows: filtered.scannedRows, records: filtered.records },
        };
      }

      const upstream = await fetchAllowed(target, CSV_TIMEOUT_MS);
      const headers = {
        ...corsHeaders,
        'x-capiv-data-source': 'official',
        'content-type': upstream.headers.get('content-type') || 'application/octet-stream',
        'cache-control': upstream.headers.get('cache-control') || 'public, max-age=900',
      };
      const disposition = upstream.headers.get('content-disposition');
      const lastModified = upstream.headers.get('last-modified');
      const etag = upstream.headers.get('etag');
      if (disposition) headers['content-disposition'] = disposition;
      if (lastModified) headers['last-modified'] = lastModified;
      if (etag) headers.etag = etag;
      return { status: upstream.status, headers, body: upstream.body };
    } catch (error) {
      return {
        status: 502,
        headers: { ...corsHeaders, 'x-capiv-error-source': errorSource(error) },
        body: `No se pudo consultar la fuente oficial: ${error.message}`,
      };
    }
  },
});

async function checkHealth(force = false) {
  if (!force && healthCache && healthCache.expiresAt > Date.now()) {
    return healthCache.value;
  }

  const [mirror, officialSource] = await Promise.all([
    inspectMirrorStatus(),
    probeOfficialSource(),
  ]);

  const value = {
    proxy: 'ok',
    checkedAt: new Date().toISOString(),
    mirror,
    officialSource,
  };
  healthCache = { value, expiresAt: Date.now() + HEALTH_CACHE_TTL_MS };
  return value;
}

async function inspectMirrorStatus() {
  if (!process.env.AzureWebJobsStorage) {
    return { available: false, degraded: false, detail: 'Almacenamiento espejo no configurado' };
  }
  try {
    const statusJson = await downloadMirroredJson('mirror-status.json');
    if (statusJson && typeof statusJson === 'object') {
      const failures = Number(statusJson.failures) || 0;
      const degraded = failures > 0 || statusJson.healthy === false;
      const lastSuccessAt = typeof statusJson.lastSuccessAt === 'string'
        ? statusJson.lastSuccessAt
        : (!degraded && typeof statusJson.generatedAt === 'string' ? statusJson.generatedAt : undefined);
      return {
        available: true,
        degraded,
        failures,
        generatedAt: lastSuccessAt || statusJson.catalogUpdatedAt || undefined,
        lastRunAt: typeof statusJson.generatedAt === 'string' ? statusJson.generatedAt : undefined,
        catalogUpdatedAt: typeof statusJson.catalogUpdatedAt === 'string' ? statusJson.catalogUpdatedAt : undefined,
        years: Array.isArray(statusJson.years) ? statusJson.years : undefined,
        lastRunYears: Array.isArray(statusJson.lastRunYears) ? statusJson.lastRunYears : undefined,
        detail: degraded ? `Última sincronización del espejo tuvo ${failures} error(es)` : undefined,
      };
    }
    const container = await getProductionContainer();
    const props = await container.getBlobClient('catalog.json').getProperties(blobOptions());
    return {
      available: true,
      degraded: false,
      generatedAt: props.lastModified ? props.lastModified.toISOString() : undefined,
      catalogUpdatedAt: props.lastModified ? props.lastModified.toISOString() : undefined,
    };
  } catch (error) {
    if (error.statusCode === 404) {
      return { available: false, degraded: false, detail: 'Espejo todavía sin publicar' };
    }
    return { available: false, degraded: true, detail: `Error al leer espejo: ${error.message}` };
  }
}

async function probeOfficialSource() {
  const startedAt = Date.now();
  try {
    const response = await fetchAllowed(validateTarget(DATASET_URL), HEALTH_TIMEOUT_MS);
    const latencyMs = Date.now() - startedAt;
    if (response.ok) {
      return {
        status: 'ok',
        probeKind: 'ckan_metadata',
        httpStatus: response.status,
        latencyMs,
      };
    }
    return {
      status: 'down',
      probeKind: 'ckan_metadata',
      httpStatus: response.status,
      latencyMs,
      detail: `datos.gob.ar respondió HTTP ${response.status}`,
    };
  } catch (error) {
    return {
      status: 'down',
      probeKind: 'ckan_metadata',
      latencyMs: Date.now() - startedAt,
      detail: error.message || 'Sin respuesta de datos.gob.ar',
    };
  }
}

async function fetchAreaProductionBatch(areaId, years) {
  let resourceByYear;
  let usedOfficial = false;
  const output = {};

  await mapWithConcurrency(years, BATCH_YEAR_CONCURRENCY, async (year) => {
    const cacheKey = `year:${year}|${areaId}`;
    const cached = getProductionCache(cacheKey);
    if (cached) {
      output[year] = { scannedRows: cached.scannedRows, records: cached.records };
      return;
    }

    const persisted = await loadPreFilteredProduction(year, areaId);
    if (persisted) {
      setProductionCache(cacheKey, persisted);
      output[year] = { scannedRows: persisted.scannedRows, records: persisted.records };
      return;
    }

    if (!resourceByYear) {
      const { value: dataset } = await loadDataset();
      resourceByYear = indexAnnualResources(dataset.result?.resources || []);
    }
    const resource = resourceByYear[year];
    if (!resource?.url) {
      output[year] = { scannedRows: 0, records: [], missingYear: true };
      return;
    }

    const target = validateTarget(resource.url);
    const filtered = await filterProductionByArea(target, areaId, year);
    if (filtered.source === 'official') usedOfficial = true;
    output[year] = { scannedRows: filtered.scannedRows, records: filtered.records };
  });

  return {
    areaId,
    source: usedOfficial ? 'official' : 'mirror',
    years: output,
  };
}

async function resolveCanonicalAnnualYear(target) {
  try {
    const { value: dataset } = await loadDataset();
    const byYear = indexAnnualResources(dataset.result?.resources || []);
    const targetHref = canonicalizeHref(target);
    for (const [yearStr, resource] of Object.entries(byYear)) {
      if (!resource?.url) continue;
      try {
        if (canonicalizeHref(new URL(resource.url)) === targetHref) {
          return Number(yearStr);
        }
      } catch {
        // Ignore malformed catalog resource URL.
      }
    }
  } catch {
    // Catalog unavailable — do not allow arbitrary URLs to touch the shared year namespace.
  }
  return undefined;
}

function canonicalizeHref(url) {
  return `${url.hostname.toLowerCase()}${decodeURIComponent(url.pathname)}`;
}

async function filterProductionByArea(target, areaId, canonicalYear) {
  const cacheKey = canonicalYear
    ? `year:${canonicalYear}|${areaId}`
    : `url:${target.toString()}|${areaId}`;
  const cached = getProductionCache(cacheKey);
  if (cached) return { ...cached, source: 'cache' };

  if (canonicalYear) {
    const persisted = await loadPreFilteredProduction(canonicalYear, areaId);
    if (persisted) {
      setProductionCache(cacheKey, persisted);
      return persisted;
    }
  }

  const { stream: source, sourceKind } = await getProductionSource(target, canonicalYear);

  let scannedRows = 0;
  const records = [];
  await parseCsvStream(source, sourceKind, (row) => {
    scannedRows++;
    if (textValue(row.idareapermisoconcesion, row.cod_area) !== areaId) return;
    records.push({
      idareapermisoconcesion: areaId,
      idpozo: textValue(row.idpozo),
      sigla: textValue(row.sigla),
      anio: textValue(row.anio),
      mes: textValue(row.mes),
      prod_pet: textValue(row.prod_pet, row.prod_petroleo, row.petroleo),
      prod_gas: textValue(row.prod_gas, row.gas),
      prod_agua: textValue(row.prod_agua, row.agua),
      iny_agua: textValue(row.iny_agua, row.agua_iny, row.inyeccion_agua),
      iny_gas: textValue(row.iny_gas, row.gas_iny, row.inyeccion_gas),
    });
  });

  const value = { scannedRows, records, source: sourceKind };
  if (canonicalYear) await persistFilteredProduction(canonicalYear, areaId, records);
  setProductionCache(cacheKey, value);
  return value;
}

/**
 * Safely streams a Readable into csv-parse while forwarding source errors to
 * the parser so an upstream abort/timeout or Blob read error never emits an
 * unhandled 'error' event that crashes the Azure Functions worker process.
 */
async function parseCsvStream(source, sourceKind, onRow) {
  const parser = parse({
    bom: true,
    columns: (headers) => headers.map((header) => String(header).trim().toLowerCase()),
    skip_empty_lines: true,
    relax_column_count: true,
  });

  const onSourceError = (err) => {
    const wrapped = wrapStreamError(err, sourceKind);
    parser.destroy(wrapped);
  };

  source.on('error', onSourceError);
  source.pipe(parser);

  try {
    for await (const row of parser) {
      onRow(row);
    }
  } catch (error) {
    throw wrapStreamError(error, sourceKind);
  } finally {
    source.off('error', onSourceError);
    if (typeof source.destroy === 'function' && !source.destroyed) {
      source.destroy();
    }
  }
}

function wrapStreamError(error, sourceKind) {
  if (error && typeof error.capivSource === 'string') return error;
  const wrapped = error instanceof Error ? error : new Error(String(error));
  wrapped.capivSource = sourceKind === 'official' ? 'capiv-official' : 'capiv-proxy';
  return wrapped;
}

function getProductionCache(key) {
  const cached = productionCache.get(key);
  if (!cached) return undefined;
  if (cached.expiresAt > Date.now()) return cached.value;
  productionCache.delete(key);
  return undefined;
}

function setProductionCache(key, value) {
  productionCache.set(key, { value, expiresAt: Date.now() + CACHE_TTL_MS });
  while (productionCache.size > MAX_PRODUCTION_CACHE_ENTRIES) {
    const oldestKey = productionCache.keys().next().value;
    if (oldestKey) productionCache.delete(oldestKey);
    else break;
  }
}

async function loadYearCompleteMarker(year) {
  const cached = yearMarkerCache.get(year);
  if (cached && cached.expiresAt > Date.now()) return cached.value;
  if (cached) yearMarkerCache.delete(year);

  if (!process.env.AzureWebJobsStorage) return { exists: false };
  try {
    const container = await getProductionContainer();
    const markerBuffer = await container
      .getBlobClient(`filtered/${year}/_complete.json`)
      .downloadToBuffer(undefined, undefined, blobOptions());
    const parsed = JSON.parse(markerBuffer.toString('utf8'));
    const generation = typeof parsed.generation === 'string' && /^[A-Za-z0-9_-]{1,64}$/.test(parsed.generation)
      ? parsed.generation
      : undefined;
    const value = {
      exists: true,
      generation,
      scannedRows: Number(parsed.scannedRows) || 0,
      generatedAt: parsed.generatedAt,
    };
    yearMarkerCache.set(year, { value, expiresAt: Date.now() + CACHE_TTL_MS });
    return value;
  } catch (error) {
    if (error.statusCode === 404) {
      const value = { exists: false };
      yearMarkerCache.set(year, { value, expiresAt: Date.now() + 2 * 60 * 1000 });
      return value;
    }
    throw error;
  }
}

async function loadPreFilteredProduction(year, areaId) {
  if (!year || !process.env.AzureWebJobsStorage) return undefined;
  let marker = { exists: false };
  try {
    marker = await loadYearCompleteMarker(year);
  } catch (markerError) {
    console.warn(`No se pudo verificar _complete.json para ${year}: ${markerError.message}`);
  }

  const encodedArea = encodeURIComponent(areaId);
  const blobPath = marker.exists && marker.generation
    ? `filtered/${year}/${marker.generation}/${encodedArea}.ndjson`
    : `filtered/${year}/${encodedArea}.ndjson`;

  try {
    const container = await getProductionContainer();
    const recordsBuffer = await container
      .getBlobClient(blobPath)
      .downloadToBuffer(undefined, undefined, blobOptions());
    const records = recordsBuffer.toString('utf8')
      .split(/\r?\n/)
      .filter(Boolean)
      .map((line) => JSON.parse(line));
    return {
      scannedRows: marker.scannedRows || records.length,
      records,
      source: 'mirror',
    };
  } catch (error) {
    if (error.statusCode === 404) {
      // Only trust a negative lookup when the year has an explicit committed marker.
      if (marker.exists) {
        return { scannedRows: marker.scannedRows || 0, records: [], source: 'mirror' };
      }
      return undefined;
    }
    console.warn(`No se pudo leer el recorte ${blobPath}: ${error.message}`);
    return undefined;
  }
}

async function persistFilteredProduction(year, areaId, records) {
  if (!year || !process.env.AzureWebJobsStorage) return;
  try {
    const container = await getProductionContainer();
    const body = records.map((record) => JSON.stringify(record)).join('\n') + (records.length ? '\n' : '');
    await container
      .getBlockBlobClient(`filtered/${year}/${encodeURIComponent(areaId)}.ndjson`)
      .uploadData(Buffer.from(body), {
        blobHTTPHeaders: { blobContentType: 'application/x-ndjson; charset=utf-8' },
        ...blobOptions(),
      });
  } catch (error) {
    console.warn(`No se pudo guardar el recorte ${year}/${areaId}: ${error.message}`);
  }
}

// datos.energia.gob.ar resets connections from Azure IP ranges, so the CSVs and
// filtered/ caches are published by proxy/scripts/mirror-capiv.py from an
// on-prem server. The live source is only a fallback for years not mirrored.
async function getProductionSource(target, canonicalYear) {
  if (canonicalYear) {
    const mirrored = await downloadMirroredBlob(`${canonicalYear}.csv`);
    if (mirrored) return { stream: mirrored, sourceKind: 'mirror' };
  }

  const response = await fetchAllowed(target, CSV_TIMEOUT_MS);
  if (!response.ok || !response.body) {
    throw officialError(`recurso anual HTTP ${response.status}`);
  }
  return { stream: Readable.fromWeb(response.body), sourceKind: 'official' };
}

async function downloadMirroredBlob(name) {
  if (!process.env.AzureWebJobsStorage) return undefined;
  try {
    const container = await getProductionContainer();
    const download = await container.getBlobClient(name).download(0, undefined, blobOptions());
    if (download.contentLength > 0 && download.readableStreamBody) return download.readableStreamBody;
  } catch (error) {
    if (error.statusCode !== 404) console.warn(`No se pudo leer ${name}: ${error.message}`);
  }
  return undefined;
}

async function downloadMirroredJsonWithMeta(name) {
  if (!process.env.AzureWebJobsStorage) return undefined;
  try {
    const container = await getProductionContainer();
    const client = container.getBlobClient(name);
    const buffer = await client.downloadToBuffer(undefined, undefined, blobOptions());
    if (buffer.length === 0) return undefined;
    let lastModified;
    try {
      const props = await client.getProperties(blobOptions());
      lastModified = props.lastModified;
    } catch {
      // Optional metadata.
    }
    return { data: JSON.parse(buffer.toString('utf8')), lastModified };
  } catch (error) {
    if (error.statusCode !== 404) console.warn(`No se pudo leer JSON ${name}: ${error.message}`);
  }
  return undefined;
}

async function downloadMirroredJson(name) {
  const result = await downloadMirroredJsonWithMeta(name);
  return result?.data;
}

function blobOptions() {
  if (typeof AbortSignal !== 'undefined' && typeof AbortSignal.timeout === 'function') {
    return { abortSignal: AbortSignal.timeout(BLOB_TIMEOUT_MS) };
  }
  return {};
}

async function getProductionContainer() {
  if (!productionContainerPromise) {
    productionContainerPromise = (async () => {
      const service = BlobServiceClient.fromConnectionString(process.env.AzureWebJobsStorage);
      const container = service.getContainerClient(PRODUCTION_CONTAINER);
      await container.createIfNotExists(blobOptions());
      return container;
    })().catch((error) => {
      productionContainerPromise = undefined;
      throw error;
    });
  }
  return productionContainerPromise;
}

function parseYearsParam(raw) {
  const value = String(raw || '').trim();
  if (!value) throw new Error('Falta el parámetro years.');
  const years = new Set();
  for (const part of value.split(',')) {
    const token = part.trim();
    if (!token) continue;
    const rangeMatch = token.match(/^(\d{4})-(\d{4})$/);
    if (rangeMatch) {
      const start = Number(rangeMatch[1]);
      const end = Number(rangeMatch[2]);
      if (start > end || start < 1900 || end > new Date().getFullYear() + 1) {
        throw new Error('Rango de años inválido.');
      }
      for (let year = start; year <= end; year++) years.add(year);
      continue;
    }
    if (!/^\d{4}$/.test(token)) throw new Error('Parámetro years inválido.');
    const year = Number(token);
    if (year < 1900 || year > new Date().getFullYear() + 1) throw new Error('Año fuera de rango.');
    years.add(year);
  }
  if (years.size === 0 || years.size > 35) throw new Error('Cantidad de años inválida.');
  return [...years].sort((a, b) => a - b);
}

function indexAnnualResources(resources) {
  const candidatesByYear = new Map();
  for (const resource of resources) {
    if (String(resource.format).toUpperCase() !== 'CSV') continue;
    const normalizedName = normalize(resource.name);
    if (!normalizedName.includes('produccion de pozos de gas y petroleo')) continue;
    if (normalizedName.includes('ddjj abiertas y cerradas') || normalizedName.includes('no convencional')) continue;
    const match = normalizedName.match(/\b(20\d{2}|19\d{2})\b/);
    if (!match) continue;
    const year = Number(match[1]);
    const list = candidatesByYear.get(year) || [];
    list.push(resource);
    candidatesByYear.set(year, list);
  }
  const output = {};
  for (const [year, candidates] of candidatesByYear) {
    output[year] = [...candidates].sort((a, b) => String(b.last_modified || '').localeCompare(String(a.last_modified || '')))[0];
  }
  return output;
}

async function buildAreaCatalog() {
  if (catalogCache && catalogCache.expiresAt > Date.now()) {
    return { value: catalogCache.value, source: 'cache', updatedAt: catalogCache.updatedAt };
  }
  const mirrored = await downloadMirroredJsonWithMeta('catalog.json');
  if (Array.isArray(mirrored?.data)) {
    const updatedAt = mirrored.lastModified?.toISOString();
    catalogCache = { value: mirrored.data, updatedAt, expiresAt: Date.now() + CACHE_TTL_MS };
    return { value: mirrored.data, source: 'mirror', updatedAt };
  }

  const { value: dataset } = await loadDataset();
  const wells = (dataset.result?.resources || [])
    .filter((resource) => String(resource.format).toUpperCase() === 'CSV' && normalize(resource.name) === 'capitulo iv pozos')
    .sort((a, b) => String(b.last_modified || '').localeCompare(String(a.last_modified || '')))[0];
  if (!wells?.url) throw officialError('no se encontró el recurso Capítulo IV - Pozos');

  const csvResponse = await fetchAllowed(validateTarget(wells.url), CSV_TIMEOUT_MS);
  if (!csvResponse.ok || !csvResponse.body) throw officialError(`recurso de pozos HTTP ${csvResponse.status}`);
  const byArea = new Map();
  await parseCsvStream(Readable.fromWeb(csvResponse.body), 'official', (row) => {
    const areaId = textValue(row.cod_area, row.idareapermisoconcesion);
    const areaName = textValue(row.area, row.areapermisoconcesion);
    if (!areaId || !areaName) return;
    const company = textValue(row.empresa);
    const existing = byArea.get(areaId);
    if (existing) {
      if (company) existing.companies.add(company);
    } else {
      byArea.set(areaId, {
        province: textValue(row.provincia) || 'Sin provincia',
        areaId,
        areaName,
        basin: textValue(row.cuenca),
        companies: new Set(company ? [company] : []),
      });
    }
  });
  const value = [...byArea.values()]
    .map((area) => ({ ...area, companies: [...area.companies] }))
    .sort((a, b) => `${a.province}|${a.areaName}`.localeCompare(`${b.province}|${b.areaName}`, 'es'));
  catalogCache = { value, expiresAt: Date.now() + CACHE_TTL_MS };
  return { value, source: 'official' };
}

async function loadDataset() {
  if (datasetCache?.expiresAt > Date.now()) {
    return { value: datasetCache.value, source: 'cache', updatedAt: datasetCache.updatedAt };
  }

  const mirrored = await downloadMirroredJsonWithMeta('resources.json');
  const mirroredValid = mirrored?.data?.success && Array.isArray(mirrored.data.result?.resources);
  const mirroredFresh = mirroredValid && (!mirrored.lastModified || (Date.now() - mirrored.lastModified.getTime()) <= RESOURCES_MIRROR_MAX_AGE_MS);

  if (mirroredFresh) {
    const updatedAt = mirrored.lastModified?.toISOString();
    datasetCache = { value: mirrored.data, updatedAt, expiresAt: Date.now() + CACHE_TTL_MS };
    return { value: mirrored.data, source: 'mirror', updatedAt };
  }

  try {
    const response = await fetchAllowed(validateTarget(DATASET_URL), METADATA_TIMEOUT_MS);
    if (!response.ok) throw officialError(`catálogo oficial HTTP ${response.status}`);
    const value = await response.json();
    if (!value?.success || !Array.isArray(value.result?.resources)) {
      throw officialError('el catálogo oficial devolvió una respuesta inválida');
    }
    datasetCache = { value, expiresAt: Date.now() + CACHE_TTL_MS };
    return { value, source: 'official' };
  } catch (error) {
    // If official CKAN is down but we still have a stale mirrored resources.json, use it as fallback.
    if (mirroredValid) {
      const updatedAt = mirrored.lastModified?.toISOString();
      datasetCache = { value: mirrored.data, updatedAt, expiresAt: Date.now() + CACHE_TTL_MS };
      return { value: mirrored.data, source: 'mirror', updatedAt };
    }
    throw error;
  }
}

function officialError(message) {
  const error = new Error(message);
  error.capivSource = 'capiv-official';
  return error;
}

function errorSource(error) {
  return error && typeof error.capivSource === 'string' ? error.capivSource : 'capiv-proxy';
}

async function mapWithConcurrency(items, concurrency, worker) {
  let nextIndex = 0;
  let firstError;
  const workerCount = Math.max(1, Math.min(concurrency, items.length));
  await Promise.allSettled(Array.from({ length: workerCount }, async () => {
    while (nextIndex < items.length && !firstError) {
      const current = nextIndex++;
      try {
        await worker(items[current], current);
      } catch (error) {
        if (!firstError) firstError = error;
        return;
      }
    }
  }));
  if (firstError) throw firstError;
}

function textValue(...values) {
  for (const value of values) if (value !== undefined && value !== null && String(value).trim()) return String(value).trim();
  return '';
}

function normalize(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function validateAreaId(areaId) {
  const value = String(areaId).trim();
  if (!value || value.length > 100 || /[\u0000-\u001f]/.test(value)) {
    throw new Error('El identificador de área no es válido.');
  }
  return value;
}

function validateTarget(rawUrl) {
  const target = new URL(rawUrl);
  if (!['http:', 'https:'].includes(target.protocol) || !ALLOWED_HOSTS.has(target.hostname)) {
    throw new Error('El destino solicitado no está permitido.');
  }
  if (target.port && target.port !== '80' && target.port !== '443') {
    throw new Error('El puerto solicitado no está permitido.');
  }
  target.username = '';
  target.password = '';
  return target;
}

async function fetchAllowed(initialTarget, timeoutMs = METADATA_TIMEOUT_MS) {
  let target = initialTarget;
  for (let redirect = 0; redirect <= 5; redirect++) {
    let response;
    try {
      const options = {
        redirect: 'manual',
        headers: { 'user-agent': 'Quintana-CapIV-Addin/1.0' },
      };
      if (typeof AbortSignal !== 'undefined' && typeof AbortSignal.timeout === 'function' && timeoutMs > 0) {
        options.signal = AbortSignal.timeout(timeoutMs);
      }
      response = await fetch(target, options);
    } catch (error) {
      const isTimeout = error?.name === 'TimeoutError' || error?.name === 'AbortError';
      throw officialError(
        isTimeout
          ? `tiempo de espera agotado al consultar ${target.hostname}`
          : `sin respuesta de ${target.hostname}: ${error.message || error}`,
      );
    }
    if (![301, 302, 303, 307, 308].includes(response.status)) return response;
    const location = response.headers.get('location');
    if (!location) return response;
    target = validateTarget(new URL(location, target).toString());
  }
  throw officialError('La fuente oficial devolvió demasiadas redirecciones.');
}
