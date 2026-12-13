'use strict';

// The page itself. It knows nothing about files, Python or PowerShell.
// Everything outside the browser goes through the `portal` functions (see README.md).

const $ = (id) => document.getElementById(id);
const state = { templates: [], templateId: null, file: null, folder: null, folderPicked: false, editor: null, busy: '' };

// The steps run in this order. Each one must succeed before the next starts.
const STEPS = [
  { id: 'setup', label: 'PowerShell', working: 'Checking…' },
  { id: 'markdown', label: 'Markdown', working: 'Checking for problems…' },
  { id: 'word', label: 'Word file', working: 'Creating…' },
  { id: 'pages', label: 'Page numbers', working: 'Updating…' },
];
const MARKS = { good: '✓', bad: '✕', warn: '!', working: '' };

function el(tag, props = {}, ...children) {
  const node = Object.assign(document.createElement(tag), props);
  node.append(...children);
  return node;
}

function showTemplates() {
  $('covers').replaceChildren(...state.templates.map((template) => {
    const input = el('input', { type: 'radio', name: 'template', value: template.id, checked: template.id === state.templateId });
    input.addEventListener('change', () => { state.templateId = template.id; changed(); });
    return el('label', { className: 'cover' },
      input,
      el('img', { src: template.cover, alt: '' }),
      el('span', { className: 'name', textContent: template.name }));
  }));
}

function showPath(target, name, where) {
  target.replaceChildren(el('span', { className: 'name', textContent: name }));
  if (where) target.append(el('span', { className: 'where', textContent: where }));
}

function refresh() {
  if (state.file) showPath($('file-path'), state.file.name, state.file.folder);
  if (state.folderPicked) showPath($('folder-path'), state.folder);
  else $('folder-path').replaceChildren(el('span', { className: 'none', textContent: 'Same folder as the Markdown file' }));
  $('reset-folder').hidden = !(state.file && state.folderPicked && state.folder !== state.file.folder);

  const missing = [];
  if (!state.templateId) missing.push('a template');
  if (!state.file) missing.push('a Markdown file');
  $('hint').textContent = missing.length ? `Choose ${missing.join(' and ')} first.` : '';
  $('convert').disabled = $('check').disabled = Boolean(state.busy) || missing.length > 0;
  $('convert').textContent = state.busy === 'convert' ? 'Converting…' : 'Convert';
  $('check').textContent = state.busy === 'check' ? 'Checking…' : 'Check only';
  $('try-example').hidden = Boolean(state.file);
  for (const control of [$('choose-file'), $('try-example'), $('choose-folder'), $('reset-folder'), ...document.querySelectorAll('.cover input')]) {
    control.disabled = Boolean(state.busy);
  }
}

// An old result no longer matches once a choice changes.
function changed() {
  resetSteps();
  showOutcome('');
  refresh();
}

function showOutcome(kind, ...children) {
  $('outcome').className = `outcome ${kind}`;
  $('outcome').replaceChildren(...children);
}

function resetSteps() {
  $('steps').replaceChildren(...STEPS.map((step, index) => el('li', { className: 'step', id: `step-${step.id}` },
    el('span', { className: 'mark', textContent: String(index + 1), ariaHidden: 'true' }),
    el('span', {},
      el('span', { className: 'label', textContent: step.label }),
      el('span', { className: 'state', textContent: 'Waiting' })))));
}

// kind is working, good, bad or warn.
function setStep(id, kind, text) {
  const item = $(`step-${id}`);
  item.className = `step ${kind}`;
  item.removeAttribute('aria-current');
  if (kind === 'working') item.setAttribute('aria-current', 'step');
  item.querySelector('.mark').textContent = MARKS[kind];
  item.querySelector('.state').textContent = text;
}

const NOT_RESPONDING = 'The portal is not responding. Close this page and start it again from the shortcut.';

function explain(error) {
  return error instanceof PortalError ? error.message : NOT_RESPONDING;
}

// Runs something a button asked for, and says so on the page if it fails.
async function attempt(action) {
  try {
    return await action();
  } catch (error) {
    showOutcome('bad', el('h2', { textContent: explain(error) }));
    return null;
  }
}

function openProblemButton(line, index) {
  const button = el('button', { type: 'button', textContent: `Open in ${state.editor}`, ariaLabel: `Open in ${state.editor}, ${line}` });
  button.addEventListener('click', () => portal.openProblem(index).catch((error) => { button.after(el('span', { className: 'where', textContent: explain(error) })); button.remove(); }));
  return button;
}

function showProblems(problems) {
  showOutcome('bad',
    el('h2', { textContent: problems.length === 1 ? 'Fix this problem, save the Markdown file, and try again' : `Fix these ${problems.length} problems, save the Markdown file, and try again` }),
    el('ul', { className: 'problems' }, ...problems.map((problem, index) => {
      const line = problem.line ? `Line ${problem.line}` : 'Whole file';
      const inOtherFile = problem.file && problem.file !== state.file.name;
      return el('li', {},
        el('span', { className: 'spot', textContent: line }),
        el('span', { textContent: inOtherFile ? `${problem.file}: ${problem.message}` : problem.message }),
        ...(state.editor ? [openProblemButton(line, index)] : []));
    })));
}

function showSaved(saved, pagesUpdated) {
  const open = el('button', { type: 'button', className: 'primary', textContent: 'Open in Word' });
  const folder = el('button', { type: 'button', textContent: 'Open folder' });
  open.addEventListener('click', () => attempt(() => portal.openInWord()));
  folder.addEventListener('click', () => attempt(() => portal.openFolder()));
  showOutcome('good',
    el('h2', { textContent: `Saved ${saved.name}` }),
    el('p', { className: 'where', textContent: saved.folder }),
    ...(pagesUpdated ? [] : [el('p', { textContent: 'The page numbers still need updating. In Word, press Ctrl+A, then F9, and save.' })]),
    el('div', { className: 'actions' }, open, folder));
}

function askToReplace(result) {
  $('replace-text').textContent = `${result.name} is already in ${result.folder}. Replacing it cannot be undone.`;
  const dialog = $('replace');
  dialog.returnValue = 'cancel';
  dialog.showModal();
  return new Promise((resolve) => {
    dialog.addEventListener('close', () => resolve(dialog.returnValue === 'replace'), { once: true });
  });
}

// Runs one step and returns its result. A step that breaks counts as failed.
async function runStep(id, action) {
  setStep(id, 'working', STEPS.find((step) => step.id === id).working);
  try {
    return await action();
  } catch (error) {
    return { ok: false, message: explain(error) };
  }
}

function fail(id, text, result) {
  setStep(id, 'bad', text);
  if (result.problems?.length) showProblems(result.problems);
  else showOutcome('bad', el('h2', { textContent: result.message || 'The converter stopped without giving a reason.' }));
}

async function runSteps(checkOnly) {
  const job = { templateId: state.templateId, file: state.file.path, folder: state.folder };

  const setup = await runStep('setup', () => portal.checkSetup());
  if (!setup.ok) return fail('setup', 'Not ready', setup);
  setStep('setup', 'good', 'Installed');

  const markdown = await runStep('markdown', () => portal.checkMarkdown(job));
  if (!markdown.ok) {
    const count = markdown.problems?.length ?? 0;
    return fail('markdown', count === 0 ? 'Could not check' : count === 1 ? '1 problem' : `${count} problems`, markdown);
  }
  setStep('markdown', 'good', 'No problems');
  if (checkOnly) {
    return showOutcome('good',
      el('h2', { textContent: 'No problems found' }),
      el('p', { textContent: 'The file is ready to convert. No Word file was created.' }));
  }

  let word = await runStep('word', () => portal.createWord({ ...job, replace: false }));
  if (word.exists) {
    setStep('word', 'warn', 'Waiting for your answer');
    if (!await askToReplace(word)) {
      setStep('word', 'warn', 'Kept the existing file');
      return undefined;
    }
    word = await runStep('word', () => portal.createWord({ ...job, replace: true }));
  }
  if (!word.ok) return fail('word', 'Not saved', word);
  setStep('word', 'good', 'Saved');

  // The Word file is already usable, so a failure here is a warning.
  const pages = await runStep('pages', () => portal.updatePages());
  if (pages.ok) setStep('pages', 'good', 'Updated');
  else setStep('pages', 'warn', 'Update in Word');
  return showSaved(word, pages.ok);
}

async function run(kind) {
  state.busy = kind;
  resetSteps();
  showOutcome('');
  refresh();
  $('steps').scrollIntoView({ block: 'nearest' });
  try {
    await runSteps(kind === 'check');
  } finally {
    state.busy = '';
    refresh();
    $(kind).focus({ preventScroll: true });
  }
}

function useFile(file) {
  if (!file) return;
  state.file = file;
  if (!state.folderPicked) state.folder = file.folder;
  changed();
}

$('choose-file').addEventListener('click', async () => useFile(await attempt(() => portal.chooseFile())));

$('try-example').addEventListener('click', async () => {
  useFile(await attempt(() => portal.copyExample()));
  if (state.file) $('choose-file').focus();
});

$('choose-folder').addEventListener('click', async () => {
  const folder = await attempt(() => portal.chooseFolder());
  if (!folder) return;
  state.folder = folder;
  state.folderPicked = true;
  changed();
});

$('reset-folder').addEventListener('click', () => {
  state.folder = state.file.folder;
  state.folderPicked = false;
  changed();
  $('choose-folder').focus();
});

$('convert').addEventListener('click', () => run('convert'));
$('check').addEventListener('click', () => run('check'));

$('quit').addEventListener('click', async () => {
  try {
    await portal.quit();
  } catch { /* It had already stopped. */ }
  document.body.replaceChildren(el('div', { className: 'stopped' },
    el('h1', { textContent: 'The portal has stopped' }),
    el('p', { textContent: 'You can close this tab. Use the shortcut to start it again.' })));
});

async function start() {
  resetSteps();
  const setup = await attempt(() => portal.start());
  if (!setup) return;
  state.templates = setup.templates;
  state.editor = setup.editor;
  state.templateId = setup.templates.some((t) => t.id === setup.lastTemplateId) ? setup.lastTemplateId : null;
  $('warnings').textContent = (setup.warnings || []).join('\n');
  showTemplates();
  refresh();
}

start();
