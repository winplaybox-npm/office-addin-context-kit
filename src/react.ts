import { useEffect, useState } from 'react';
import { whenOfficeReady, type OfficeReadyResult, type ReadyOptions } from './index.js';

export type OfficeReadyState = { status: 'loading' } | OfficeReadyResult | { status: 'error'; error: unknown };

/**
 * React adapter for whenOfficeReady. Options are read on mount; pass a new `key` to the component to re-run.
 * During SSR it returns `{ status: 'loading' }`.
 */
export function useOfficeReady(options: Omit<ReadyOptions, 'signal'> = {}): OfficeReadyState {
  const [state, setState] = useState<OfficeReadyState>({ status: 'loading' });
  useEffect(() => {
    const controller = new AbortController();
    whenOfficeReady({ ...options, signal: controller.signal }).then(
      (result) => { if (!controller.signal.aborted) setState(result); },
      (error: unknown) => { if (!controller.signal.aborted) setState({ status: 'error', error }); },
    );
    return () => controller.abort();
  }, []);
  return state;
}
