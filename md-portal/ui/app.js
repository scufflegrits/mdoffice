'use strict';

// The page itself. It knows nothing about files, Python or PowerShell.
// Everything outside the browser goes through the `portal` functions (see README.md).

const $ = (id) => document.getElementById(id);
const state = { templates: [], templateId: null, leaveOut: new Set(), file: null, folder: null, folderPicked: false, editor: null, checking: false, passed: false, busy: '', noReviewFileFor: null, review: null };

// The steps run in this order. Each one must succeed before the next starts.
const STEPS = [
  { id: 'setup', label: 'PowerShell', working: 'Checking…' },
  { id: 'markdown', label: 'Markdown', working: 'Checking…' },
  { id: 'word', label: 'Word file', working: 'Creating…' },
  { id: 'pages', label: 'Page numbers', working: 'Updating…' },
];
const MARKS = { good: '✓', bad: '✕', warn: '!' };
const SHOW_TIME_AFTER = 5; // Seconds. Shorter waits only need the spinner.

function el(tag, { dataset, ...props } = {}, ...children) {
  const node = Object.assign(document.createElement(tag), props);
  Object.assign(node.dataset, dataset);
  node.append(...children);
  return node;
}

function showTemplates() {
  $('covers').replaceChildren(...state.templates.map((template) => {
    const input = el('input', { type: 'radio', name: 'template', value: template.id, checked: template.id === state.templateId });
    input.addEventListener('change', () => {
      state.templateId = template.id;
      if ($('remember').checked) saveSelection();
      changed();
    });
    const cover = el('label', { className: 'cover' },
      input,
      el('img', { src: template.cover, alt: '' }),
      el('span', { className: 'name', textContent: template.name }));
    return el('div', { className: 'tile' }, cover, ...(template.supplement ? [supplementBox(template)] : []));
  }));
}

// A template with a supplement starts with it ticked. Clearing the box gives the official template's look.
function supplementBox(template) {
  const box = el('input', { type: 'checkbox', checked: !state.leaveOut.has(template.id) });
  box.addEventListener('change', () => {
    if (box.checked) state.leaveOut.delete(template.id);
    else state.leaveOut.add(template.id);
    if (state.templateId === template.id) changed();
  });
  return el('label', { className: 'use-supplement' }, box, 'Use supplement');
}

// Saves the chosen template for next time, or forgets it when the box is cleared.
function saveSelection() {
  return attempt(() => portal.rememberTemplate($('remember').checked ? state.templateId : null));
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
  if (!state.file) missing.push('a Markdown document');
  if (!state.templateId) missing.push('a template');
  $('hint').textContent = missing.length ? `Choose ${missing.join(' and ')} first.` : '';
  // Convert stays available when there are problems, because it always checks again.
  $('convert').disabled = Boolean(state.busy) || missing.length > 0;
  $('check').disabled = Boolean(state.busy) || state.checking;
  $('check').hidden = missing.length > 0;
  $('convert').textContent = state.busy === 'convert' ? 'Converting…' : 'Convert';
  $('try-example').hidden = Boolean(state.file);
  for (const control of [$('draft'), $('choose-file'), $('try-example'), $('choose-folder'), $('reset-folder'), ...document.querySelectorAll('.tile input')]) {
    control.disabled = Boolean(state.busy);
  }
}

function ready() {
  return Boolean(state.file && state.templateId);
}

// The document or template changed, so the old result no longer applies.
function changed() {
  if (ready()) {
    check();
  } else {
    clearSteps();
    showOutcome('');
    refresh();
  }
}

// The folder does not affect the check, only a Word file that was already saved.
function folderChanged() {
  if (state.passed) {
    waitStep('word');
    waitStep('pages');
    showReady();
  }
  refresh();
}

function showOutcome(kind, ...children) {
  $('outcome').className = `outcome ${kind}`;
  $('outcome').replaceChildren(...children);
}

function drawSteps() {
  $('steps').replaceChildren(...STEPS.map((step) => el('li', { className: 'step', id: `step-${step.id}`, dataset: { working: step.working } },
    el('span', { className: 'mark', ariaHidden: 'true' }),
    el('span', {},
      el('span', { className: 'label', textContent: step.label }),
      el('span', { className: 'state', textContent: 'Waiting' })))));
}

const timers = {};

// kind is good, bad, warn, working, or empty for a step that has not run.
function setStep(id, kind, text) {
  clearInterval(timers[id]);
  const item = $(`step-${id}`);
  item.className = `step ${kind}`;
  item.removeAttribute('aria-current');
  item.querySelector('.mark').textContent = MARKS[kind] || '';
  item.querySelector('.state').textContent = text;
}

function waitStep(id) {
  setStep(id, '', 'Waiting');
}

// Shows a spinner, and the time so far if it takes a while.
function startStep(id) {
  const item = $(`step-${id}`);
  if (item.classList.contains('working')) return;
  const text = item.dataset.working;
  const started = Date.now();
  setStep(id, 'working', text);
  item.setAttribute('aria-current', 'step');
  timers[id] = setInterval(() => {
    const seconds = Math.floor((Date.now() - started) / 1000);
    if (seconds < SHOW_TIME_AFTER) return;
    const time = seconds < 60 ? `${seconds} seconds` : `${Math.floor(seconds / 60)} min ${seconds % 60} sec`;
    item.querySelector('.state').textContent = `${text} ${time}`;
  }, 1000);
}

// PowerShell is checked once, when the page opens, so its result stays.
function clearSteps() {
  state.passed = false;
  for (const id of ['markdown', 'word', 'pages']) waitStep(id);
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
    el('h2', { textContent: problems.length === 1 ? 'Fix this problem and save the file, then click Check again or Convert' : `Fix these ${problems.length} problems and save the file, then click Check again or Convert` }),
    el('ul', { className: 'problems' }, ...problems.map((problem, index) => {
      const line = problem.line ? `Line ${problem.line}` : 'Whole file';
      const inOtherFile = problem.file && problem.file !== state.file.name;
      return el('li', {},
        el('span', { className: 'spot', textContent: line }),
        el('span', { textContent: inOtherFile ? `${problem.file}: ${problem.message}` : problem.message }),
        ...(state.editor ? [openProblemButton(line, index)] : []));
    })));
}

function showReady() {
  showOutcome('good',
    el('h2', { textContent: 'No problems found' }),
    el('p', { textContent: 'Click Convert to create the Word file.' }),
    ...(state.review ? [el('p', { className: 'hint', textContent: state.review })] : []),
    ...(state.supplement ? [el('p', { className: 'hint', textContent: state.supplement })] : []));
}

function showSaved(saved, pages) {
  const open = el('button', { type: 'button', className: 'primary', textContent: 'Open in Word' });
  const folder = el('button', { type: 'button', textContent: 'Open folder' });
  open.addEventListener('click', () => attempt(() => portal.openInWord(saved.resultId)));
  folder.addEventListener('click', () => attempt(() => portal.openFolder(saved.resultId)));
  showOutcome('good',
    el('h2', { textContent: `Saved ${saved.name}` }),
    el('p', { className: 'where', textContent: saved.folder }),
    ...(pages.message ? [el('p', { textContent: pages.message })] : []),
    ...(pages.ok ? [] : [el('p', { textContent: 'In Word, press Ctrl+A then F9. Update each entire list. Select the fields in each header and footer, press F9, then save.' })]),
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

function askWithoutReviewFile(result) {
  $('review-file-text').textContent = `${result.message} Continue without sidecar exclusions? Reviewer notes in Markdown may appear in Word.`;
  const dialog = $('review-file');
  dialog.returnValue = 'cancel';
  dialog.showModal();
  return new Promise((resolve) => {
    dialog.addEventListener('close', () => resolve(dialog.returnValue === 'proceed'), { once: true });
  });
}

// Runs one step and returns its result. A step that breaks counts as failed.
async function runStep(id, action) {
  startStep(id);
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

// Remembers a success. After a failure, the next call tries again.
let setupCheck = null;
function ensureSetup() {
  setupCheck ??= (async () => {
    const setup = await runStep('setup', () => portal.checkSetup());
    if (!setup.ok) setupCheck = null;
    setStep('setup', setup.ok ? 'good' : 'bad', setup.ok ? 'Installed' : 'Not ready');
    return setup;
  })();
  return setupCheck;
}

// Only one check or conversion runs at a time. If a choice changes during a check, the old
// check finishes without being shown, and the newest one runs next. isLatest() tells them apart.
let latest = 0;
let queue = Promise.resolve();
function inTurn(work) {
  const mine = ++latest;
  const isLatest = () => mine === latest;
  queue = queue.catch(() => {}).then(() => (isLatest() ? work(isLatest) : undefined));
  return queue;
}

// Returns true if the document can be converted.
async function checkDocument(job, isLatest, forConversion = false) {
  state.passed = false;
  state.review = null;
  const setup = await ensureSetup();
  if (!isLatest()) return false;
  if (!setup.ok) {
    waitStep('markdown');
    fail('setup', 'Not ready', setup);
    return false;
  }
  startStep('markdown');
  let markdown;
  try {
    markdown = await portal.checkMarkdown({ ...job, forConversion });
    if (markdown.diagramId) job.diagramId = markdown.diagramId;
  } catch (error) {
    markdown = { ok: false, message: explain(error) };
  }
  if (!isLatest()) return false;
  if (markdown.reviewFileMissing) {
    if (!await askWithoutReviewFile(markdown) || !isLatest()) {
      state.passed = false;
      state.review = null;
      setStep('markdown', 'warn', 'Stopped');
      showOutcome('warn', el('h2', { textContent: 'Conversion stopped' }),
        el('p', { textContent: 'Create the review sidecar or choose Check or Convert again to proceed without it.' }));
      return false;
    }
    job.noReviewFile = true;
    state.noReviewFileFor = job.file;
    try {
      markdown = await portal.checkMarkdown({ ...job, forConversion });
      if (markdown.diagramId) job.diagramId = markdown.diagramId;
    } catch (error) {
      markdown = { ok: false, message: explain(error) };
    }
    if (!isLatest()) return false;
  }
  if (markdown.reviewFileChanged) {
    state.noReviewFileFor = null;
    job.noReviewFile = false;
    try {
      markdown = await portal.checkMarkdown({ ...job, forConversion });
      if (markdown.diagramId) job.diagramId = markdown.diagramId;
    } catch (error) {
      markdown = { ok: false, message: explain(error) };
    }
    if (!isLatest()) return false;
  }
  if (!markdown.ok) {
    const count = markdown.problems?.length ?? 0;
    fail('markdown', count === 0 ? 'Could not check' : count === 1 ? '1 problem' : `${count} problems`, markdown);
    return false;
  }
  if (markdown.warnings?.length) setStep('markdown', 'warn', markdown.warnings.join(' '));
  else setStep('markdown', 'good', 'No problems');
  state.passed = true;
  state.supplement = markdown.supplement || null;
  state.review = markdown.review || null;
  return true;
}

function currentJob() {
  return { templateId: state.templateId, file: state.file.path, folder: state.folder, supplement: !state.leaveOut.has(state.templateId),
    noReviewFile: state.noReviewFileFor === state.file.path };
}

function beginSteps() {
  clearSteps();
  showOutcome('');
  if ($('step-setup').classList.contains('good')) startStep('markdown');
}

// Runs in the background, so the choices stay available.
async function check() {
  state.checking = true;
  beginSteps();
  refresh();
  const job = currentJob();
  await inTurn(async (isLatest) => {
    const passed = await checkDocument(job, isLatest);
    if (!isLatest()) return;
    if (passed) showReady();
    state.checking = false;
    refresh();
  });
}

async function convert() {
  state.busy = 'convert';
  state.checking = false;
  beginSteps();
  refresh();
  $('steps').scrollIntoView({ block: 'nearest' });
  const job = currentJob();
  try {
    await inTurn(async (isLatest) => {
      try {
        if (await checkDocument(job, isLatest, true)) {
          job.draft = $('draft').checked;
          await createWord(job);
        }
      } finally {
        if (job.diagramId) await portal.releaseDiagrams(job.diagramId);
      }
    });
  } finally {
    state.busy = '';
    refresh();
    $('convert').focus({ preventScroll: true });
  }
}

async function createWord(job) {
  let word = await runStep('word', () => portal.createWord({ ...job, replace: false }));
  if (word.diagramId) job.diagramId = word.diagramId;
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
  const pages = await runStep('pages', () => portal.updatePages(word.resultId));
  if (pages.ok) setStep('pages', 'good', 'Updated');
  else setStep('pages', 'warn', 'Update in Word');
  if (pages.unavailable) return showOutcome('warn', el('p', { textContent: pages.message }));
  return showSaved(word, pages);
}

// Runs something that opens a file or folder window. Nothing else can start until it closes.
async function pick(button, action) {
  state.busy = 'pick';
  refresh();
  const picked = await attempt(action);
  state.busy = '';
  refresh();
  button.focus();
  return picked;
}

function useFile(file) {
  if (!file) return;
  if (state.file && state.file.path !== file.path) {
    $('draft').checked = false;
    state.noReviewFileFor = null;
  }
  state.file = file;
  if (!state.folderPicked) state.folder = file.folder;
  changed();
}

$('choose-file').addEventListener('click', async () => useFile(await pick($('choose-file'), () => portal.chooseFile())));

$('try-example').addEventListener('click', async () => {
  useFile(await attempt(() => portal.useExample()));
  if (state.file) $('choose-file').focus();
});

$('choose-folder').addEventListener('click', async () => {
  const folder = await pick($('choose-folder'), () => portal.chooseFolder());
  if (!folder) return;
  state.folder = folder;
  state.folderPicked = true;
  folderChanged();
});

$('reset-folder').addEventListener('click', () => {
  state.folder = state.file.folder;
  state.folderPicked = false;
  folderChanged();
  $('choose-folder').focus();
});

$('remember').addEventListener('change', saveSelection);

$('convert').addEventListener('click', convert);
$('check').addEventListener('click', async () => {
  $('steps').scrollIntoView({ block: 'nearest' });
  await check();
  if (document.activeElement === document.body) $('check').focus({ preventScroll: true });
});

$('quit').addEventListener('click', async () => {
  try {
    await portal.quit();
  } catch { /* It had already stopped. */ }
  document.body.replaceChildren(el('div', { className: 'stopped' },
    el('h1', { textContent: 'The portal has stopped' }),
    el('p', { textContent: 'You can close this tab. Use the shortcut to start it again.' })));
});

async function start() {
  drawSteps();
  refresh();
  const setup = await attempt(() => portal.start());
  if (!setup) return;
  state.templates = setup.templates;
  state.editor = setup.editor;
  state.templateId = setup.templates.some((t) => t.id === setup.rememberedTemplateId) ? setup.rememberedTemplateId : null;
  $('remember').checked = Boolean(state.templateId);
  $('warnings').textContent = (setup.warnings || []).join('\n');
  showTemplates();
  changed();
  // The Word to Markdown tab may load before or after this point, so it can pick up the setup either way.
  window.portalSetup = setup;
  window.startWordMd?.(setup);

  const powerShell = await ensureSetup();
  if (!powerShell.ok && latest === 0) fail('setup', 'Not ready', powerShell);
}

start();
