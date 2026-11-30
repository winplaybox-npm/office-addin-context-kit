/* global Word, document, console */
// Word task pane using office-addin-context-kit. Load Office.js from the Microsoft CDN in taskpane.html first.
import { describeResult, whenOfficeReady } from 'office-addin-context-kit';

const status = document.getElementById('status');
const button = document.getElementById('insert');

const result = await whenOfficeReady({ hosts: ['word'], requirements: [{ name: 'WordApi', minVersion: '1.3' }] });
status.textContent = describeResult(result);

if (result.status === 'ready') {
  button.disabled = false;
  button.addEventListener('click', async () => {
    try {
      await Word.run(async (context) => {
        context.document.body.insertParagraph('Hello from office-addin-context-kit', 'End');
        await context.sync();
      });
    } catch (error) {
      // Do not hide Office.js errors: show the real message and keep it in the console.
      console.error(error);
      status.textContent = `Word error: ${error instanceof Error ? error.message : String(error)}`;
    }
  });
}
