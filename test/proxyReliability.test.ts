// @vitest-environment node
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { runInNewContext } from 'node:vm';
import { describe, expect, it, vi } from 'vitest';

interface ProxyResponse {
  status: number;
  headers: Record<string, string>;
  jsonBody?: unknown;
  body?: string;
}

type Handler = (request: { method: string; headers: Headers; query: URLSearchParams }) => Promise<ProxyResponse>;

function createFakeBlobStorage(blobs: Record<string, string>, opts: { failStreamFor?: string } = {}) {
  const accessedBlobs: string[] = [];
  const uploadedBlobs: string[] = [];
  const makeError404 = (name: string) => Object.assign(new Error(`Blob not found: ${name}`), { statusCode: 404 });

  const container = {
    createIfNotExists: async () => undefined,
    getBlobClient: (name: string) => ({
      downloadToBuffer: async () => {
        accessedBlobs.push(name);
        if (!(name in blobs)) throw makeError404(name);
        return Buffer.from(blobs[name], 'utf8');
      },
      download: async () => {
        accessedBlobs.push(name);
        if (opts.failStreamFor === name) {
          const failingStream = new Readable({
            read() {
              this.push('idareapermisoconcesion,idpozo,sigla,anio,mes,prod_pet\n');
              process.nextTick(() => this.destroy(new Error('Simulated mid-stream blob failure')));
            },
          });
          return { contentLength: 100, readableStreamBody: failingStream };
        }
        if (!(name in blobs)) throw makeError404(name);
        const content = Buffer.from(blobs[name], 'utf8');
        return {
          contentLength: content.length,
          readableStreamBody: Readable.from([content]),
        };
      },
      getProperties: async () => {
        accessedBlobs.push(`props:${name}`);
        if (!(name in blobs)) throw makeError404(name);
        return { lastModified: new Date() };
      },
    }),
    getBlockBlobClient: (name: string) => ({
      uploadData: async () => {
        uploadedBlobs.push(name);
      },
    }),
  };

  return {
    accessedBlobs,
    uploadedBlobs,
    BlobServiceClient: {
      fromConnectionString: () => ({
        getContainerClient: () => container,
      }),
    },
  };
}

function loadProxyWithStorage(
  remoteFetch: typeof fetch,
  blobs?: Record<string, string>,
  storageOpts?: { failStreamFor?: string },
) {
  const filename = resolve('proxy/src/functions/proxy.js');
  const realRequire = createRequire(filename);
  const storage = blobs ? createFakeBlobStorage(blobs, storageOpts) : undefined;
  let handler: Handler | undefined;

  runInNewContext(readFileSync(filename, 'utf8'), {
    require: (name: string) => {
      if (name === '@azure/functions') {
        return {
          app: {
            setup: () => undefined,
            http: (_route: string, options: { handler: Handler }) => {
              handler = options.handler;
            },
          },
        };
      }
      if (name === '@azure/storage-blob') {
        if (storage) return { BlobServiceClient: storage.BlobServiceClient };
        return { BlobServiceClient: { fromConnectionString: () => { throw new Error('Unexpected storage access'); } } };
      }
      return realRequire(name);
    },
    fetch: remoteFetch,
    process: { env: blobs ? { AzureWebJobsStorage: 'UseDevelopmentStorage=true' } : {} },
    URL,
    Buffer,
    AbortSignal,
    console,
  }, { filename });

  return {
    handler: handler!,
    accessedBlobs: storage?.accessedBlobs ?? [],
    uploadedBlobs: storage?.uploadedBlobs ?? [],
  };
}

describe('proxy reliability, mirror fallback, and batch endpoint', () => {
  it('serves ?resources=1 from mirrored resources.json even when datos.gob.ar is down', async () => {
    const mirroredResources = {
      success: true,
      result: {
        resources: [{ id: 'w', name: 'Capítulo IV - Pozos', format: 'CSV', url: 'https://datos.energia.gob.ar/pozos.csv' }],
      },
    };
    const remoteFetch = vi.fn<typeof fetch>(async () => {
      throw new Error('ECONNRESET');
    });
    const { handler } = loadProxyWithStorage(remoteFetch, {
      'resources.json': JSON.stringify(mirroredResources),
    });

    const res = await handler({ method: 'GET', headers: new Headers(), query: new URLSearchParams('resources=1') });
    expect(res.status).toBe(200);
    expect(res.jsonBody).toEqual(mirroredResources);
    expect(res.headers['x-capiv-data-source']).toBe('mirror');
    expect(remoteFetch).not.toHaveBeenCalled();
  });

  it('reports official source down and mirror degraded accurately in ?health=1', async () => {
    const remoteFetch = vi.fn<typeof fetch>(async () => new Response('Service Unavailable', { status: 503 }));
    const { handler } = loadProxyWithStorage(remoteFetch, {
      'mirror-status.json': JSON.stringify({
        generatedAt: '2026-12-04T12:00:00Z',
        lastSuccessAt: null,
        healthy: false,
        catalogUpdatedAt: '2026-12-04T06:00:00Z',
        years: [2024, 2025, 2026],
        failures: 1,
      }),
    });

    const res = await handler({ method: 'GET', headers: new Headers(), query: new URLSearchParams('health=1') });
    expect(res.status).toBe(200);
    expect(res.jsonBody).toMatchObject({
      proxy: 'ok',
      mirror: { available: true, degraded: true, failures: 1 },
      officialSource: { status: 'down', httpStatus: 503, probeKind: 'ckan_metadata' },
    });
  });

  it('returns 0 rows immediately from _complete.json without scanning 200MB raw CSV for canonical annual URL', async () => {
    const url = 'https://datos.energia.gob.ar/dataset/x/resource/y/download/produccion-2010.csv';
    const mirroredResources = {
      success: true,
      result: {
        resources: [
          { id: 'w', name: 'Capítulo IV - Pozos', format: 'CSV', url: 'https://datos.energia.gob.ar/pozos.csv' },
          { id: 'p2010', name: 'Producción de Pozos de Gas y Petróleo - 2010', format: 'CSV', url },
        ],
      },
    };
    const remoteFetch = vi.fn<typeof fetch>(async () => {
      throw new Error('Should never fetch live CSV');
    });
    const { handler, accessedBlobs } = loadProxyWithStorage(remoteFetch, {
      'resources.json': JSON.stringify(mirroredResources),
      'filtered/2010/_complete.json': JSON.stringify({ scannedRows: 420000, generatedAt: '2026-12-04T12:00:00Z' }),
      '2010.csv': 'idareapermisoconcesion,idpozo,sigla,anio,mes,prod_pet\nOTHER,1,W1,2010,1,10\n',
    });

    const res = await handler({
      method: 'GET',
      headers: new Headers(),
      query: new URLSearchParams({ url, areaId: 'EFO' }),
    });

    expect(res.status).toBe(200);
    expect(res.jsonBody).toEqual({ scannedRows: 420000, records: [] });
    expect(accessedBlobs).not.toContain('2010.csv');
    expect(remoteFetch).not.toHaveBeenCalled();
  });

  it('serves atomic generation-prefixed blobs via ?production=1 batch endpoint', async () => {
    const row2025 = JSON.stringify({
      idareapermisoconcesion: 'CMOE',
      idpozo: '10',
      sigla: 'CMOE-1',
      anio: '2025',
      mes: '6',
      prod_pet: '120',
      prod_gas: '30',
      prod_agua: '40',
      iny_agua: '5',
      iny_gas: '0',
    });
    const remoteFetch = vi.fn<typeof fetch>(async () => {
      throw new Error('Should never hit upstream when mirrored');
    });
    const { handler } = loadProxyWithStorage(remoteFetch, {
      'filtered/2024/_complete.json': JSON.stringify({ generation: '20261204T180000Z', scannedRows: 500000 }),
      'filtered/2025/_complete.json': JSON.stringify({ generation: '20261204T180500Z', scannedRows: 510000 }),
      'filtered/2025/20261204T180500Z/CMOE.ndjson': `${row2025}\n`,
      // Stale legacy blob from a previous generation must be ignored when generation is set.
      'filtered/2024/CMOE.ndjson': `${row2025}\n`,
    });

    const res = await handler({
      method: 'GET',
      headers: new Headers(),
      query: new URLSearchParams({ production: '1', areaId: 'CMOE', years: '2024,2025' }),
    });

    expect(res.status).toBe(200);
    expect(res.headers['x-capiv-data-source']).toBe('mirror');
    expect(res.jsonBody).toEqual({
      areaId: 'CMOE',
      source: 'mirror',
      years: {
        2024: { scannedRows: 500000, records: [] },
        2025: { scannedRows: 510000, records: [JSON.parse(row2025)] },
      },
    });
    expect(remoteFetch).not.toHaveBeenCalled();
  });

  it('prevents non-canonical legacy URLs from polluting the shared year-scoped cache', async () => {
    const canonicalUrl = 'https://datos.energia.gob.ar/dataset/capiv/resource/a/download/produccion-2025.csv';
    const unrelatedUrl = 'https://datos.energia.gob.ar/dataset/other/resource/b/download/unrelated-2025.csv';
    const mirroredResources = {
      success: true,
      result: {
        resources: [
          { id: 'w', name: 'Capítulo IV - Pozos', format: 'CSV', url: 'https://datos.energia.gob.ar/pozos.csv' },
          { id: 'p2025', name: 'Producción de Pozos de Gas y Petróleo - 2025', format: 'CSV', url: canonicalUrl },
        ],
      },
    };
    const remoteFetch = vi.fn<typeof fetch>(async (input) => {
      if (String(input) === unrelatedUrl) {
        return new Response('idareapermisoconcesion,idpozo,sigla,anio,mes,prod_pet\nCMOE,99,FAKE,2025,1,99999\n');
      }
      return new Response('Not found', { status: 404 });
    });
    const { handler, uploadedBlobs } = loadProxyWithStorage(remoteFetch, {
      'resources.json': JSON.stringify(mirroredResources),
      'filtered/2025/_complete.json': JSON.stringify({ generation: 'gen1', scannedRows: 100 }),
      'filtered/2025/gen1/CMOE.ndjson': `${JSON.stringify({ idareapermisoconcesion: 'CMOE', idpozo: '1', sigla: 'REAL', anio: '2025', mes: '1', prod_pet: '10' })}\n`,
    });

    const unrelatedRes = await handler({
      method: 'GET',
      headers: new Headers(),
      query: new URLSearchParams({ url: unrelatedUrl, areaId: 'CMOE' }),
    });
    expect(unrelatedRes.status).toBe(200);
    expect(uploadedBlobs).toEqual([]);

    const batchRes = await handler({
      method: 'GET',
      headers: new Headers(),
      query: new URLSearchParams({ production: '1', areaId: 'CMOE', years: '2025' }),
    });
    expect(batchRes.status).toBe(200);
    expect((batchRes.jsonBody as { years: Record<string, { records: Array<{ sigla: string }> }> }).years['2025'].records[0].sigla).toBe('REAL');
  });

  it('catches mid-body CSV stream errors cleanly without crashing the worker', async () => {
    const canonicalUrl = 'https://datos.energia.gob.ar/dataset/capiv/resource/a/download/produccion-2023.csv';
    const mirroredResources = {
      success: true,
      result: {
        resources: [
          { id: 'w', name: 'Capítulo IV - Pozos', format: 'CSV', url: 'https://datos.energia.gob.ar/pozos.csv' },
          { id: 'p2023', name: 'Producción de Pozos de Gas y Petróleo - 2023', format: 'CSV', url: canonicalUrl },
        ],
      },
    };
    const remoteFetch = vi.fn<typeof fetch>(async () => new Response('Not found', { status: 404 }));
    const { handler } = loadProxyWithStorage(
      remoteFetch,
      {
        'resources.json': JSON.stringify(mirroredResources),
        '2023.csv': 'placeholder',
      },
      { failStreamFor: '2023.csv' },
    );

    const res = await handler({
      method: 'GET',
      headers: new Headers(),
      query: new URLSearchParams({ url: canonicalUrl, areaId: 'CMOE' }),
    });
    expect(res.status).toBe(502);
    expect(res.headers['x-capiv-error-source']).toBe('capiv-proxy');
    expect(res.body).toContain('Simulated mid-stream blob failure');
  });

  it('tags upstream failures with x-capiv-error-source: capiv-official', async () => {
    const remoteFetch = vi.fn<typeof fetch>(async () => new Response('Bad Gateway', { status: 502 }));
    const { handler } = loadProxyWithStorage(remoteFetch);

    const res = await handler({ method: 'GET', headers: new Headers(), query: new URLSearchParams('resources=1') });
    expect(res.status).toBe(502);
    expect(res.headers['x-capiv-error-source']).toBe('capiv-official');
  });
});
