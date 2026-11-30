import type { OfficeLike, RawReadyInfo } from '../src/index.js';

export function mockOffice(
  info: RawReadyInfo | 'never' | Error,
  sets: Record<string, number> | null = { WordApi: 1.4, ExcelApi: 1.12 },
  version = '16.0.17000.10000',
): OfficeLike {
  return {
    onReady: () => (info === 'never' ? new Promise(() => {}) : info instanceof Error ? Promise.reject(info) : Promise.resolve(info)),
    context: {
      diagnostics: { version },
      ...(sets
        ? { requirements: { isSetSupported: (name: string, min?: string | number) => name in sets && (min === undefined || Number(sets[name]) >= Number(min)) } }
        : {}),
    },
  };
}
