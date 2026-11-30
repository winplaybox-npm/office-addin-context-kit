# office-addin-context-kit

[![CI](https://github.com/winplaybox-npm/office-addin-context-kit/actions/workflows/ci.yml/badge.svg)](https://github.com/winplaybox-npm/office-addin-context-kit/actions/workflows/ci.yml)
[![npm](https://img.shields.io/npm/v/office-addin-context-kit.svg)](https://www.npmjs.com/package/office-addin-context-kit)

Typed, testable helpers around Office.js readiness, host/platform detection and requirement-set checks for Office Add-ins. Optional React hook. Zero dependencies.

This is a community package. It is not affiliated with or endorsed by Microsoft. It does **not** bundle or load Office.js: load Office.js from the official CDN (`https://appsforoffice.microsoft.com/lib/1/hosted/office.js`) as Microsoft requires.

## Install

```sh
npm install office-addin-context-kit
```

## Usage

```ts
import { whenOfficeReady, describeResult } from 'office-addin-context-kit';

const result = await whenOfficeReady({
  hosts: ['word'],
  requirements: [{ name: 'WordApi', minVersion: '1.3' }],
  timeoutMs: 10_000,
});

switch (result.status) {
  case 'ready':       // result.context: { host, platform, rawHost, rawPlatform, version }
    break;
  case 'unsupported': // result.reasons: host / requirement / requirements-api-missing
  case 'unavailable': // Office.js not loaded (e.g. page opened in a normal browser tab)
  case 'timed-out':
    showMessage(describeResult(result));
}
```

- `whenOfficeReady` wraps `Office.onReady` with a timeout, abort signal and typed result union. If `Office.onReady` itself rejects, the promise rejects with `OfficeContextError` (original error in `cause`), so real Office.js errors are never hidden.
- Hosts are normalized to `word | excel | powerpoint | outlook | onenote | project | access | visio | unknown` (or `null` outside a host); platforms to `pc | mac | web | ios | android | universal | unknown`.
- `checkRequirement`, `checkRequirements` and `isSetSupported` wrap `Office.context.requirements.isSetSupported` and return explicit results when the API is missing.
- Every function accepts an injected `office` object, so tests and non-Office previews do not need a live host. Importing the package has no side effects and never patches Office objects. Word/Excel APIs are never called.

### React

```tsx
import { useOfficeReady } from 'office-addin-context-kit/react';

function App() {
  const state = useOfficeReady({ hosts: ['word'] });
  if (state.status === 'loading') return <Spinner />;
  if (state.status === 'error') throw state.error;
  if (state.status !== 'ready') return <p>{describeResult(state)}</p>;
  return <TaskPane />;
}
```

React is an optional peer dependency used only by the `/react` entry point.

## Example

[`examples/word-taskpane`](examples/word-taskpane) is a minimal Word task pane: it waits for readiness, requires `WordApi 1.3`, and shows Office.js errors instead of swallowing them.

## Host notes

- `Office.onReady` resolves with `host: null` when the page is opened outside an Office client; restrict `hosts` to treat that as unsupported.
- Requirement-set support differs between Windows, Mac, web, iOS and Android, and between Office versions. Always check sets at runtime instead of assuming by platform.
- Older hosts may lack `Office.context.requirements`; this is reported as `requirements-api-missing`.

Official references:
[Office.onReady](https://learn.microsoft.com/javascript/api/office#office-office-onready-function(1)) ·
[Requirement sets](https://learn.microsoft.com/office/dev/add-ins/develop/office-versions-and-requirement-sets) ·
[Specify Office hosts and API requirements](https://learn.microsoft.com/office/dev/add-ins/develop/specify-office-hosts-and-api-requirements) ·
[Word requirement sets](https://learn.microsoft.com/javascript/api/requirement-sets/word/word-api-requirement-sets)

## License

MIT. Microsoft, Office, Word, Excel, PowerPoint and Outlook are trademarks of the Microsoft group of companies.
