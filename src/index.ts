/** Minimal structural view of the Office.js global. Office.js itself is never bundled or imported. */
export interface OfficeLike {
  onReady?: (callback?: (info: RawReadyInfo) => void) => Promise<RawReadyInfo>;
  context?: {
    requirements?: { isSetSupported(name: string, minVersion?: string | number): boolean };
    diagnostics?: { version?: string; host?: string; platform?: string };
  };
}

export interface RawReadyInfo {
  host: string | null;
  platform: string | null;
}

export type OfficeHost = 'word' | 'excel' | 'powerpoint' | 'outlook' | 'onenote' | 'project' | 'access' | 'visio' | 'unknown';
export type OfficePlatform = 'pc' | 'mac' | 'web' | 'ios' | 'android' | 'universal' | 'unknown';

export interface OfficeContextInfo {
  readonly host: OfficeHost | null;
  readonly platform: OfficePlatform | null;
  readonly rawHost: string | null;
  readonly rawPlatform: string | null;
  readonly version: string | null;
}

export interface Requirement {
  name: string;
  minVersion?: string | number;
}

export type UnsupportedReason =
  | { kind: 'host'; host: OfficeHost | null; allowed: readonly OfficeHost[] }
  | { kind: 'requirement'; requirement: Requirement }
  | { kind: 'requirements-api-missing' };

export type OfficeReadyResult =
  | { status: 'ready'; context: OfficeContextInfo }
  | { status: 'unsupported'; context: OfficeContextInfo; reasons: readonly UnsupportedReason[] }
  | { status: 'unavailable'; reason: 'no-office-global' | 'no-on-ready' }
  | { status: 'timed-out'; timeoutMs: number };

export interface ReadyOptions {
  /** Office global to use. Defaults to `globalThis.Office`, resolved when called. Pass `null` to simulate a non-Office page. */
  office?: OfficeLike | null;
  /** Fail with `timed-out` if Office.onReady has not resolved in time. Default 10000 ms; `0` disables. */
  timeoutMs?: number;
  /** Hosts the add-in supports; anything else is `unsupported`. Default: any host. */
  hosts?: readonly OfficeHost[];
  /** Requirement sets that must be supported once ready. */
  requirements?: readonly Requirement[];
  /** What to do when Office.js is not loaded: return `unavailable` (default) or throw. */
  onMissingOffice?: 'return' | 'throw';
  signal?: AbortSignal;
}

export class OfficeContextError extends Error {
  constructor(message: string, options?: { cause?: unknown }) {
    super(message, options);
    this.name = 'OfficeContextError';
  }
}

const HOSTS: Record<string, OfficeHost> = {
  word: 'word', excel: 'excel', powerpoint: 'powerpoint', outlook: 'outlook',
  onenote: 'onenote', project: 'project', access: 'access', visio: 'visio',
};
const PLATFORMS: Record<string, OfficePlatform> = {
  pc: 'pc', mac: 'mac', officeonline: 'web', web: 'web', ios: 'ios', android: 'android', universal: 'universal',
};

export function normalizeHost(raw: string | null | undefined): OfficeHost | null {
  if (raw === null || raw === undefined || raw === '') return null;
  return HOSTS[raw.toLowerCase()] ?? 'unknown';
}

export function normalizePlatform(raw: string | null | undefined): OfficePlatform | null {
  if (raw === null || raw === undefined || raw === '') return null;
  return PLATFORMS[raw.toLowerCase()] ?? 'unknown';
}

export function resolveOffice(office?: OfficeLike | null): OfficeLike | null {
  if (office !== undefined) return office;
  return ((globalThis as { Office?: OfficeLike }).Office) ?? null;
}

export function toContextInfo(info: RawReadyInfo, office?: OfficeLike | null): OfficeContextInfo {
  return Object.freeze({
    host: normalizeHost(info.host),
    platform: normalizePlatform(info.platform),
    rawHost: info.host ?? null,
    rawPlatform: info.platform ?? null,
    version: office?.context?.diagnostics?.version ?? null,
  });
}

export type RequirementCheck =
  | { supported: true; requirement: Requirement }
  | { supported: false; requirement: Requirement; reason: 'not-supported' | 'requirements-api-missing' };

/** Checks one requirement set. Only meaningful after Office is ready. */
export function checkRequirement(requirement: Requirement, office?: OfficeLike | null): RequirementCheck {
  const api = resolveOffice(office)?.context?.requirements;
  if (!api || typeof api.isSetSupported !== 'function') return { supported: false, requirement, reason: 'requirements-api-missing' };
  const ok = requirement.minVersion === undefined ? api.isSetSupported(requirement.name) : api.isSetSupported(requirement.name, requirement.minVersion);
  return ok ? { supported: true, requirement } : { supported: false, requirement, reason: 'not-supported' };
}

export function isSetSupported(name: string, minVersion?: string | number, office?: OfficeLike | null): boolean {
  return checkRequirement(minVersion === undefined ? { name } : { name, minVersion }, office).supported;
}

export function checkRequirements(requirements: readonly Requirement[], office?: OfficeLike | null): { supported: boolean; results: RequirementCheck[] } {
  const results = requirements.map((r) => checkRequirement(r, office));
  return { supported: results.every((r) => r.supported), results };
}

/**
 * Waits for Office.onReady and evaluates host/requirement policy.
 * Rejects with OfficeContextError only for real Office.js failures (onReady rejecting) or abort,
 * so errors are surfaced instead of being converted into a silent state.
 */
export async function whenOfficeReady(options: ReadyOptions = {}): Promise<OfficeReadyResult> {
  const office = resolveOffice(options.office);
  if (!office) {
    if (options.onMissingOffice === 'throw') throw new OfficeContextError('Office.js is not loaded (no Office global).');
    return { status: 'unavailable', reason: 'no-office-global' };
  }
  if (typeof office.onReady !== 'function') {
    if (options.onMissingOffice === 'throw') throw new OfficeContextError('Office.onReady is not available.');
    return { status: 'unavailable', reason: 'no-on-ready' };
  }
  options.signal?.throwIfAborted();

  const timeoutMs = options.timeoutMs ?? 10_000;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let onAbort: (() => void) | undefined;
  const contenders: Promise<RawReadyInfo | 'timeout'>[] = [office.onReady()];
  if (timeoutMs > 0) contenders.push(new Promise((resolve) => { timer = setTimeout(() => resolve('timeout'), timeoutMs); }));
  if (options.signal) {
    const signal = options.signal;
    contenders.push(new Promise((_, reject) => {
      onAbort = () => reject(new OfficeContextError('Waiting for Office was aborted.', { cause: signal.reason }));
      signal.addEventListener('abort', onAbort, { once: true });
    }));
  }

  let info: RawReadyInfo | 'timeout';
  try {
    info = await Promise.race(contenders);
  } catch (err) {
    if (err instanceof OfficeContextError) throw err;
    throw new OfficeContextError('Office.onReady failed.', { cause: err });
  } finally {
    if (timer !== undefined) clearTimeout(timer);
    if (onAbort) options.signal?.removeEventListener('abort', onAbort);
  }
  if (info === 'timeout') return { status: 'timed-out', timeoutMs };

  const context = toContextInfo(info ?? { host: null, platform: null }, office);
  const reasons: UnsupportedReason[] = [];
  if (options.hosts && (context.host === null || !options.hosts.includes(context.host))) {
    reasons.push({ kind: 'host', host: context.host, allowed: options.hosts });
  }
  for (const r of checkRequirements(options.requirements ?? [], office).results) {
    if (r.supported) continue;
    if (r.reason === 'requirements-api-missing') {
      if (!reasons.some((x) => x.kind === 'requirements-api-missing')) reasons.push({ kind: 'requirements-api-missing' });
    } else {
      reasons.push({ kind: 'requirement', requirement: r.requirement });
    }
  }
  return reasons.length > 0 ? { status: 'unsupported', context, reasons } : { status: 'ready', context };
}

/** Human-readable explanation of a non-ready result, for task-pane messages. */
export function describeResult(result: OfficeReadyResult): string {
  switch (result.status) {
    case 'ready':
      return `Ready in ${result.context.rawHost ?? 'unknown host'} on ${result.context.rawPlatform ?? 'unknown platform'}.`;
    case 'timed-out':
      return `Office did not become ready within ${result.timeoutMs} ms.`;
    case 'unavailable':
      return result.reason === 'no-office-global' ? 'Office.js is not loaded; open this page inside an Office application.' : 'Office.onReady is not available in this Office.js version.';
    case 'unsupported':
      return result.reasons
        .map((r) => {
          if (r.kind === 'host') return `This add-in supports ${r.allowed.join(', ')}, not ${r.host ?? 'this host'}.`;
          if (r.kind === 'requirement') return `Requirement set ${r.requirement.name}${r.requirement.minVersion !== undefined ? ` ${r.requirement.minVersion}` : ''} is not supported.`;
          return 'Requirement-set checks are not available in this host.';
        })
        .join(' ');
  }
}
