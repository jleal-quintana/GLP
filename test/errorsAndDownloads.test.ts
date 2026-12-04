import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { classifyError, CapivError, formatDiagnosticReport } from '../src/services/errors';
import { fetchAreasProduction, readCachedAreaCatalog, resetCapivSessionCache } from '../src/services/capiv';
import { consolidatedFormula } from '../src/excel/workbookBuilder';
import { chunkRowsByByteLimit } from '../src/excel/sheetLayout';
import type { AreaCatalogItem } from '../src/models/types';

const areaA: AreaCatalogItem = { areaId: 'CMOE', areaName: 'Cerro Mollar Oeste', province: 'Mendoza', companies: ['Quintana'] };
const areaB: AreaCatalogItem = { areaId: 'EFO', areaName: 'El Fortín', province: 'Neuquén', companies: ['Quintana'] };
const areaEpmd: AreaCatalogItem = { areaId: 'EPMD', areaName: 'El Portón Mendoza', province: 'Mendoza', companies: ['Quintana'] };
const areaEpnq: AreaCatalogItem = { areaId: 'EPNQ', areaName: 'El Portón Neuquén', province: 'Neuquén', companies: ['Quintana'] };

beforeEach(() => {
  resetCapivSessionCache();
  window.localStorage.clear();
  vi.resetModules();
});

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('error classification & diagnostics', () => {
  it('distinguishes RichApi Excel errors from network and official CapIV errors', () => {
    const excelErr = Object.assign(new Error('GeneralException'), {
      name: 'RichApi.Error',
      code: 'GeneralException',
      debugInfo: { errorLocation: 'Worksheet.freezePanes' },
    });
    const info = classifyError(excelErr);
    expect(info.origin).toBe('excel');
    expect(info.badge).toBe('Error de Excel');
    expect(info.technical).toContain('Worksheet.freezePanes');
  });

  it('classifies AbortError as cancelled', () => {
    const abort = Object.assign(new Error('Aborted'), { name: 'AbortError' });
    const info = classifyError(abort);
    expect(info.origin).toBe('cancelled');
  });

  it('preserves structured CapivError origin and formats diagnostic copy', () => {
    const err = new CapivError({
      origin: 'capiv_official',
      title: 'Capítulo IV caído',
      detail: 'datos.gob.ar devolvió 503',
      technical: 'HTTP 503',
      httpStatus: 503,
    });
    const info = classifyError(err);
    expect(info.origin).toBe('capiv_official');
    const report = formatDiagnosticReport('Descarga', info, 'v0.7.0');
    expect(report).toContain('CapIV v0.7.0');
    expect(report).toContain('capiv_official');
    expect(report).toContain('HTTP: 503');
  });

  it('evicts corrupted localStorage catalog cache without crashing', () => {
    window.localStorage.setItem('capiv:area-catalog:v1', JSON.stringify({ items: [null, { areaId: 123 }], cachedAt: '2026-12-04T12:00:00Z' }));
    expect(readCachedAreaCatalog()).toBeNull();
    expect(window.localStorage.getItem('capiv:area-catalog:v1')).toBeNull();
  });
});

describe('fetchAreasProduction speed, deduplication, and cancellation', () => {
  it('downloads each annual CSV only ONCE in direct mode even when multiple areas are selected', async () => {
    const currentYear = new Date().getFullYear();
    const csvUrl = `https://datos.energia.gob.ar/dataset/capiv/resource/r/download/prod-${currentYear}.csv`;
    const catalogPayload = {
      success: true,
      result: {
        resources: [
          { id: 'wells', name: 'Capítulo IV - Pozos', format: 'CSV', url: 'https://datos.energia.gob.ar/pozos.csv' },
          { id: 'prod', name: `Producción de Pozos de Gas y Petróleo - ${currentYear}`, format: 'CSV', url: csvUrl },
        ],
      },
    };
    const csvBody = [
      'idareapermisoconcesion,idpozo,sigla,anio,mes,prod_pet,prod_gas,prod_agua,iny_agua,iny_gas',
      `CMOE,1,CMOE-1,${currentYear},1,100,200,50,10,0`,
      `OTHER,2,OTH-1,${currentYear},1,999,999,999,0,0`,
      `EFO,3,EFO-1,${currentYear},2,80,150,20,0,5`,
    ].join('\n');

    const remoteFetch = vi.fn<typeof fetch>(async (input) => {
      const url = decodeURIComponent(String(input));
      if (url.includes('package_show')) return Response.json(catalogPayload);
      if (url.includes(csvUrl)) return new Response(csvBody, { status: 200 });
      return new Response('Not found', { status: 404 });
    });
    vi.stubGlobal('fetch', remoteFetch);

    const result = await fetchAreasProduction([
      { area: areaA, startYear: currentYear },
      { area: areaB, startYear: currentYear },
    ]);

    const csvCalls = remoteFetch.mock.calls.filter(([url]) => decodeURIComponent(String(url)).includes(csvUrl));
    expect(csvCalls).toHaveLength(1);
    expect(result.get('CMOE')).toHaveLength(1);
    expect(result.get('CMOE')![0].oil).toBe(100);
    expect(result.get('EFO')).toHaveLength(1);
    expect(result.get('EFO')![0].gasInjection).toBe(5);
  });

  it('splits legacy 2021 EPN records cleanly when both EPMD and EPNQ are downloaded together', async () => {
    const csv2021Url = 'https://datos.energia.gob.ar/dataset/capiv/resource/r/download/prod-2021.csv';
    const catalogPayload = {
      success: true,
      result: {
        resources: [
          { id: 'wells', name: 'Capítulo IV - Pozos', format: 'CSV', url: 'https://datos.energia.gob.ar/pozos.csv' },
          { id: 'prod2021', name: 'Producción de Pozos de Gas y Petróleo - 2021', format: 'CSV', url: csv2021Url },
        ],
      },
    };
    const csvBody = [
      'idareapermisoconcesion,idpozo,sigla,anio,mes,prod_pet,prod_gas,prod_agua,iny_agua,iny_gas',
      'EPN,10,YPF.Md.NEPnN-1029,2021,4,45,10,5,0,0',
      'EPN,11,YPF.Nq.EPnN-1019h,2021,4,65,20,8,0,0',
    ].join('\n');

    const remoteFetch = vi.fn<typeof fetch>(async (input) => {
      const url = decodeURIComponent(String(input));
      if (url.includes('package_show')) return Response.json(catalogPayload);
      if (url.includes(csv2021Url)) return new Response(csvBody, { status: 200 });
      return new Response('Not found', { status: 404 });
    });
    vi.stubGlobal('fetch', remoteFetch);

    const result = await fetchAreasProduction([
      { area: areaEpmd, startYear: 2021 },
      { area: areaEpnq, startYear: 2021 },
    ]);

    expect(result.get('EPMD')?.map((r) => r.wellName)).toEqual(['YPF.Md.NEPnN-1029']);
    expect(result.get('EPNQ')?.map((r) => r.wellName)).toEqual(['YPF.Nq.EPnN-1019h']);
  });

  it('cancels immediately when AbortSignal is aborted before fetch', async () => {
    const controller = new AbortController();
    controller.abort();
    await expect(
      fetchAreasProduction([{ area: areaA, startYear: 2025 }], { signal: controller.signal }),
    ).rejects.toMatchObject({ origin: 'cancelled' });
  });

  it('cancels a stalled mid-body CSV stream after response headers arrive', async () => {
    const currentYear = new Date().getFullYear();
    const csvUrl = `https://datos.energia.gob.ar/dataset/capiv/resource/r/download/prod-${currentYear}.csv`;
    const catalogPayload = {
      success: true,
      result: {
        resources: [
          { id: 'wells', name: 'Capítulo IV - Pozos', format: 'CSV', url: 'https://datos.energia.gob.ar/pozos.csv' },
          { id: 'prod', name: `Producción de Pozos de Gas y Petróleo - ${currentYear}`, format: 'CSV', url: csvUrl },
        ],
      },
    };
    const controller = new AbortController();
    const encoder = new TextEncoder();

    const remoteFetch = vi.fn<typeof fetch>(async (input) => {
      const url = decodeURIComponent(String(input));
      if (url.includes('package_show')) return Response.json(catalogPayload);
      if (url.includes(csvUrl)) {
        const stalledBody = new ReadableStream<Uint8Array>({
          start(streamController) {
            streamController.enqueue(encoder.encode('idareapermisoconcesion,idpozo,sigla,anio,mes,prod_pet\n'));
            setTimeout(() => controller.abort(), 30);
          },
        });
        return new Response(stalledBody, { status: 200 });
      }
      return new Response('Not found', { status: 404 });
    });
    vi.stubGlobal('fetch', remoteFetch);

    await expect(
      fetchAreasProduction([{ area: areaA, startYear: currentYear }], { signal: controller.signal }),
    ).rejects.toMatchObject({ origin: 'cancelled' });
  });
});

describe('Excel reliability helpers', () => {
  it('uses physical _Prono row count in consolidatedFormula even when intermediate blanks shorten summary', () => {
    // Example: 10 historical months (2 blanks) + 12 forecast months = 22 physical rows in _Prono (rows 13..34),
    // even though buildAreaSummary() would only have 20 rows.
    const formula = consolidatedFormula([{ areaId: 'CMOE', pronoRowCount: 22 }], 35, [1, 2]);
    expect(formula).toContain("'CMOE_Prono'!$A$13:$A$34");
    expect(formula).toContain("'CMOE_Prono'!$B$13:$B$34");
    expect(formula).toContain("'CMOE_Prono'!$C$13:$C$34");
  });

  it('splits large row arrays cleanly by byte limit', () => {
    const rows = Array.from({ length: 100 }, (_, i) => [i, 'x'.repeat(200)]);
    const chunks = chunkRowsByByteLimit(rows, 5_000, 100);
    expect(chunks.length).toBeGreaterThan(1);
    expect(chunks.flat()).toHaveLength(100);
  });
});
