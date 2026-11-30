// @vitest-environment jsdom
import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { renderToString } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import { useOfficeReady } from '../src/react.js';
import type { OfficeLike } from '../src/index.js';
import { mockOffice } from './mock.js';

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

function Status({ office }: { office: OfficeLike | null }) {
  const s = useOfficeReady({ office, hosts: ['word'] });
  return <span>{s.status === 'ready' ? `ready:${s.context.host}` : s.status}</span>;
}

describe('useOfficeReady', () => {
  it('goes from loading to ready', async () => {
    const el = document.createElement('div');
    const root = createRoot(el);
    await act(async () => root.render(<Status office={mockOffice({ host: 'Word', platform: 'OfficeOnline' })} />));
    expect(el.textContent).toBe('ready:word');
    await act(async () => root.render(<Status office={null} />));
    act(() => root.unmount());
  });

  it('reports unsupported and errors', async () => {
    const el = document.createElement('div');
    const root = createRoot(el);
    await act(async () => root.render(<Status office={mockOffice({ host: 'Excel', platform: 'PC' })} />));
    expect(el.textContent).toBe('unsupported');
    act(() => root.unmount());
    const el2 = document.createElement('div');
    const root2 = createRoot(el2);
    await act(async () => root2.render(<Status office={mockOffice(new Error('x'))} />));
    expect(el2.textContent).toBe('error');
    act(() => root2.unmount());
  });

  it('renders loading on the server', () => {
    expect(renderToString(<Status office={mockOffice({ host: 'Word', platform: 'PC' })} />)).toBe('<span>loading</span>');
  });
});
