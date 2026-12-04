// @vitest-environment node
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { runInNewContext } from 'node:vm';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const officialUrl = 'https://datos.gob.ar/api/3/action/package_show?id=energia-produccion-petroleo-gas-por-pozo-capitulo-iv';
// Direct/on-prem access queries Secretaría de Energía CKAN directly so resource URLs stay live.
const directOfficialUrl = 'https://datos.energia.gob.ar/api/3/action/package_show?id=produccion-de-petroleo-y-gas-por-pozo';
// Synthetic, offline CKAN fixture. Resource URLs remain on the Energia domain.
const wellsUrl = 'https://datos.energia.gob.ar/dataset/produccion-de-petroleo-y-gas-por-pozo/resource/fixture/download/pozos.csv';
const catalog = {
  success: true,
  result: {
    resources: [{ id: 'wells', name: 'Capítulo IV - Pozos', format: 'CSV', url: wellsUrl }],
  },
};

interface ProxyResponse {
  status: number;
  headers: Record<string, string>;
  jsonBody?: unknown;
  body?: string;
}
type Handler = (request: { method: string; headers: Headers; query: URLSearchParams }) => Promise<ProxyResponse>;

// Execute the deployable CommonJS source unchanged; intercept only SDK registration
// and external I/O. A fresh context per request scenario prevents cached datasets.
function loadProxyHandler(remoteFetch: typeof fetch): Handler {
  const filename = resolve('proxy/src/functions/proxy.js');
  const realRequire = createRequire(filename);
  let handler: Handler | undefined;
  runInNewContext(readFileSync(filename, 'utf8'), {
    require: (name: string) => {
      if (name === '@azure/functions') {
        return { app: { setup: () => {}, http: (route: string, options: { handler: Handler }) => {
          expect(route).toBe('proxy');
          handler = options.handler;
        } } };
      }
      if (name === '@azure/storage-blob') {
        return { BlobServiceClient: { fromConnectionString: () => { throw new Error('Unexpected storage access'); } } };
      }
      return realRequire(name);
    },
    fetch: remoteFetch,
    process: { env: {} },
    URL,
    Buffer,
    console,
  }, { filename });
  expect(handler).toBeTypeOf('function');
  return handler!;
}

function resourcesRequest() {
  return { method: 'GET', headers: new Headers(), query: new URLSearchParams('resources=1') };
}

beforeEach(() => vi.resetModules());
afterEach(() => vi.unstubAllGlobals());

describe('official CapIV catalog', () => {
  it('serves resources=1 through the real Azure handler using the national catalog identifier', async () => {
    const remoteFetch = vi.fn<typeof fetch>(async (input) =>
      String(input) === officialUrl
        ? Response.json(catalog)
        : new Response('Not found', { status: 404 }),
    );
    const response = await loadProxyHandler(remoteFetch)(resourcesRequest());

    expect(remoteFetch.mock.calls.map(([url]) => String(url))).toEqual([officialUrl]);
    expect(response.status).toBe(200);
    expect(response.jsonBody).toEqual(catalog);
    expect(response.headers['content-type']).toBe('application/json; charset=utf-8');
  });

  it('reports an upstream catalog failure as 502 through the real Azure handler', async () => {
    const remoteFetch = vi.fn<typeof fetch>(async () => new Response('Not found', { status: 404 }));
    const response = await loadProxyHandler(remoteFetch)(resourcesRequest());

    expect(response.status).toBe(502);
    expect(response.body).toBe('No se pudo consultar el índice oficial: catálogo oficial HTTP 404');
  });

  it('preserves the direct-access identifier in the no-proxy frontend fallback', async () => {
    const remoteFetch = vi.fn<typeof fetch>(async (input) => {
      if (String(input) === directOfficialUrl) return Response.json(catalog);
      if (String(input) === wellsUrl) {
        return new Response('cod_area,area,provincia,cuenca,empresa\nTEST,Fixture area,Fixture province,Fixture basin,Fixture company\n');
      }
      return new Response('Not found', { status: 404 });
    });
    vi.stubGlobal('fetch', remoteFetch);
    const { fetchAreaCatalog } = await import('../src/services/capiv');
    const result = fetchAreaCatalog();

    await expect(result).resolves.toEqual([{
      areaId: 'TEST', areaName: 'Fixture area', province: 'Fixture province',
      basin: 'Fixture basin', companies: ['Fixture company'],
    }]);
    expect(remoteFetch.mock.calls.map(([url]) => String(url))).toEqual([directOfficialUrl, wellsUrl]);
  });

  it.each(['proxy/scripts/mirror-capiv.py', 'scripts/sync-production-cache.ps1'])(
    '%s preserves the working direct-access catalog URL', (filename) => {
      const source = readFileSync(resolve(filename), 'utf8');
      expect(source).toContain(`= '${directOfficialUrl}'`);
    },
  );
});
