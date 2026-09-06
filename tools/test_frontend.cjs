const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const source = fs.readFileSync(require('node:path').join(__dirname, '../index.html'), 'utf8').match(/<script>([\s\S]*)<\/script>/)[1];
const elements = new Map();
function element(id) {
  if (!elements.has(id)) elements.set(id, { value: '', textContent: '', disabled: false, classList: { add() {}, remove() {}, toggle() {} }, addEventListener() {}, replaceChildren() {}, querySelectorAll() { return []; } });
  return elements.get(id);
}
const context = vm.createContext({ document: { getElementById: element }, pdfjsLib: { GlobalWorkerOptions: {} }, localStorage: { getItem() {} }, TextDecoder, URL, console });
vm.runInContext(source, context);
const run = expression => vm.runInContext(expression, context);
(async () => {
  run(`checkText = 'old'; targets = ['감사원']; invalidateResults()`);
  assert.equal(run('checkText'), '');
  assert.equal(run('targets.length'), 0);
  assert.equal(element('print').disabled, true);
  for (const path of ['../escape', '/absolute', 'a/../b', 'C:/bad', 'a\\b']) assert.throws(() => run(`safeRelativePath(${JSON.stringify(path)})`));
  assert.equal(run(`safeRelativePath('folder/자료.xlsx')`), 'folder/자료.xlsx');
  let unlock;
  context.pending = new Promise(resolve => { unlock = resolve; });
  run(`files.set('test.xlsx', {}); var executions = 0`);
  const first = run(`exclusive(async () => { executions++; await pending; })`);
  await run(`exclusive(async () => { executions++; })`);
  assert.equal(run('executions'), 1);
  assert.equal(element('files').disabled, true);
  unlock(); await first;
  assert.equal(element('files').disabled, false);

  let packageReady;
  const packageWait = new Promise(resolve => { packageReady = resolve; });
  let loadCount = 0;
  context.loadPyodide = async () => { loadCount++; return { loadPackage: () => packageWait, runPythonAsync: async () => {}, FS: { mkdirTree() {}, writeFile() {} } }; };
  context.fetch = async () => ({ ok: true, text: async () => '' });
  const init1 = run('ensurePy()'), init2 = run('ensurePy()');
  await Promise.resolve();
  assert.equal(run('py'), null);
  packageReady();
  assert.equal(await init1, await init2);
  assert.equal(loadCount, 1);

  const stream = events => {
    let sent = false;
    return { ok: true, body: { getReader: () => ({ read: async () => sent ? { done: true } : (sent = true, { done: false, value: Buffer.from(events.map(event => 'data: ' + JSON.stringify(event)).join('\n') + '\n') }) }) } };
  };
  const delta = { type: 'content_block_delta', delta: { text: 'partial' } };
  for (const tail of [[], [{ type: 'message_delta', delta: { stop_reason: 'max_tokens' } }, { type: 'message_stop' }]]) {
    context.fetch = async () => stream([delta, ...tail]);
    await assert.rejects(run(`callClaude('key', 'model', '', '', () => {})`), /완성되지/);
  }
  context.fetch = async () => stream([delta, { type: 'message_delta', delta: { stop_reason: 'end_turn' } }, { type: 'message_stop' }]);
  assert.equal(await run(`callClaude('key', 'model', '', '', () => {})`), 'partial');
  console.log('Frontend regression checks passed (state, locking, runtime initialization, ZIP paths, truncated streams).');
})().catch(error => { console.error(error); process.exitCode = 1; });
