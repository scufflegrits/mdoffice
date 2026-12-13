'use strict';

// The page itself. It knows nothing about files, Python or PowerShell.
// Everything outside the browser goes through the `portal` functions (see README.md).

const $ = (id) => document.getElementById(id);
const state = { templates: [], templateId: null, file: null, folder: null, folderPicked: false, busy: false };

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
  $('convert').disabled = state.busy || missing.length > 0;
  $('convert').textContent = state.busy ? 'Converting…' : 'Convert';
  for (const control of [$('choose-file'), $('choose-folder'), $('reset-folder'), ...document.querySelectorAll('.cover input')]) {
    control.disabled = state.busy;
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

function showProblems(problems) {
  showOutcome('bad',
    el('h2', { textContent: problems.length === 1 ? 'Fix this problem, save the Markdown file, and convert again' : `Fix these ${problems.length} problems, save the Markdown file, and convert again` }),
    el('ul', { className: 'problems' }, ...problems.map((problem) => {
      const line = problem.line ? `Line ${problem.line}` : 'Whole file';
      const inOtherFile = problem.file && problem.file !== state.file.name;
      return el('li', {},
        el('span', { className: 'spot', textContent: line }),
        el('span', { textContent: inOtherFile ? `${problem.file}: ${problem.message}` : problem.message }));
    })));
}

function showSaved(saved, pagesUpdated) {
  const open = el('button', { type: 'button', className: 'primary', textContent: 'Open in Word' });
  const folder = el('button', { type: 'button', textContent: 'Open folder' });
  open.addEventListener('click', () => portal.openInWord());
  folder.addEventListener('click', () => portal.openFolder());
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
  } catch {
    return { ok: false, message: 'The portal is not responding. Close this page and start it again from the shortcut.' };
  }
}

function fail(id, text, result) {
  setStep(id, 'bad', text);
  if (result.problems?.length) showProblems(result.problems);
  else showOutcome('bad', el('h2', { textContent: result.message || 'The converter stopped without giving a reason.' }));
}

async function runSteps() {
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

async function convert() {
  state.busy = true;
  resetSteps();
  showOutcome('');
  refresh();
  $('steps').scrollIntoView({ block: 'nearest' });
  try {
    await runSteps();
  } finally {
    state.busy = false;
    refresh();
    $('convert').focus({ preventScroll: true });
  }
}

$('choose-file').addEventListener('click', async () => {
  const file = await portal.chooseFile();
  if (!file) return;
  state.file = file;
  if (!state.folderPicked) state.folder = file.folder;
  changed();
});

$('choose-folder').addEventListener('click', async () => {
  const folder = await portal.chooseFolder();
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

$('convert').addEventListener('click', convert);

$('quit').addEventListener('click', async () => {
  await portal.quit();
  document.body.replaceChildren(el('div', { className: 'stopped' },
    el('h1', { textContent: 'The portal has stopped' }),
    el('p', { textContent: 'You can close this tab. Use the shortcut to start it again.' })));
});

async function start() {
  const setup = await portal.start();
  state.templates = setup.templates;
  state.templateId = setup.templates.some((t) => t.id === setup.lastTemplateId) ? setup.lastTemplateId : null;
  showTemplates();
  resetSteps();
  refresh();
}

start();
