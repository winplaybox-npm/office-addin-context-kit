import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  OfficeContextError,
  checkRequirements,
  describeResult,
  isSetSupported,
  normalizeHost,
  normalizePlatform,
  whenOfficeReady,
} from '../src/index.js';
import { mockOffice } from './mock.js';

afterEach(() => {
  vi.useRealTimers();
  delete (globalThis as { Office?: unknown }).Office;
});

describe('whenOfficeReady', () => {
  it('importing and calling outside Office does not throw', async () => {
    await expect(whenOfficeReady()).resolves.toEqual({ status: 'unavailable', reason: 'no-office-global' });
    await expect(whenOfficeReady({ office: null, onMissingOffice: 'throw' })).rejects.toBeInstanceOf(OfficeContextError);
    await expect(whenOfficeReady({ office: {} })).resolves.toEqual({ status: 'unavailable', reason: 'no-on-ready' });
  });

  it.each([
    ['Word', 'PC', 'word', 'pc'],
    ['Word', 'OfficeOnline', 'word', 'web'],
    ['Excel', 'Mac', 'excel', 'mac'],
    ['Outlook', 'iOS', 'outlook', 'ios'],
  ])('normalizes %s on %s', async (host, platform, h, p) => {
    const r = await whenOfficeReady({ office: mockOffice({ host, platform }) });
    expect(r).toEqual({ status: 'ready', context: { host: h, platform: p, rawHost: host, rawPlatform: platform, version: '16.0.17000.10000' } });
    expect(r.status === 'ready' && Object.isFrozen(r.context)).toBe(true);
  });

  it('uses the global Office lazily', async () => {
    (globalThis as { Office?: unknown }).Office = mockOffice({ host: 'PowerPoint', platform: 'PC' });
    const r = await whenOfficeReady();
    expect(r.status === 'ready' && r.context.host).toBe('powerpoint');
  });

  it('reports unsupported host and requirement sets', async () => {
    const r = await whenOfficeReady({
      office: mockOffice({ host: 'Excel', platform: 'PC' }),
      hosts: ['word'],
      requirements: [{ name: 'WordApi', minVersion: '1.3' }, { name: 'WordApi', minVersion: 1.9 }, { name: 'ExcelApi' }],
    });
    expect(r.status).toBe('unsupported');
    expect(r.status === 'unsupported' && r.reasons).toEqual([
      { kind: 'host', host: 'excel', allowed: ['word'] },
      { kind: 'requirement', requirement: { name: 'WordApi', minVersion: 1.9 } },
    ]);
    expect(describeResult(r)).toBe('This add-in supports word, not excel. Requirement set WordApi 1.9 is not supported.');
  });

  it('handles a host without requirement APIs', async () => {
    const r = await whenOfficeReady({ office: mockOffice({ host: 'Word', platform: 'PC' }, null), requirements: [{ name: 'A' }, { name: 'B' }] });
    expect(r.status === 'unsupported' && r.reasons).toEqual([{ kind: 'requirements-api-missing' }]);
  });

  it('null host (opened in a browser) is unsupported only when hosts are restricted', async () => {
    const office = mockOffice({ host: null, platform: null });
    expect((await whenOfficeReady({ office })).status).toBe('ready');
    expect((await whenOfficeReady({ office, hosts: ['word'] })).status).toBe('unsupported');
  });

  it('times out instead of hanging', async () => {
    vi.useFakeTimers();
    const p = whenOfficeReady({ office: mockOffice('never'), timeoutMs: 500 });
    await vi.advanceTimersByTimeAsync(500);
    await expect(p).resolves.toEqual({ status: 'timed-out', timeoutMs: 500 });
    expect(vi.getTimerCount()).toBe(0);
  });

  it('surfaces Office.onReady failures with cause', async () => {
    const boom = new Error('boom');
    const err = await whenOfficeReady({ office: mockOffice(boom) }).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(OfficeContextError);
    expect((err as Error).cause).toBe(boom);
  });

  it('supports abort', async () => {
    const c = new AbortController();
    const p = whenOfficeReady({ office: mockOffice('never'), signal: c.signal, timeoutMs: 0 });
    c.abort();
    await expect(p).rejects.toThrow(/aborted/);
    const pre = new AbortController();
    pre.abort();
    await expect(whenOfficeReady({ office: mockOffice('never'), signal: pre.signal })).rejects.toBeDefined();
  });
});

describe('requirement checks', () => {
  it('is deterministic', () => {
    const office = mockOffice({ host: 'Word', platform: 'PC' });
    expect(isSetSupported('WordApi', '1.4', office)).toBe(true);
    expect(isSetSupported('WordApi', '1.5', office)).toBe(false);
    expect(isSetSupported('WordApi', undefined, null)).toBe(false);
    expect(checkRequirements([{ name: 'WordApi' }, { name: 'Nope' }], office)).toEqual({
      supported: false,
      results: [
        { supported: true, requirement: { name: 'WordApi' } },
        { supported: false, requirement: { name: 'Nope' }, reason: 'not-supported' },
      ],
    });
  });

  it('normalizes unknown values', () => {
    expect(normalizeHost('Teams')).toBe('unknown');
    expect(normalizeHost(null)).toBeNull();
    expect(normalizePlatform('Linux')).toBe('unknown');
  });
});
