'use strict';

// The page itself. It knows nothing about files, Python or PowerShell.
// Everything outside the browser goes through the `portal` functions (see README.md).

const $ = (id) => document.getElementById(id);
const state = { templates: [], templateId: null, file: null, folder: null, folderPicked: false, busy: false, blocked: false };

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
  $('convert').disabled = state.busy || state.blocked || missing.length > 0;
  $('convert').textContent = state.busy ? 'Converting…' : 'Convert';
  for (const control of [$('choose-file'), $('choose-folder'), $('reset-folder'), ...document.querySelectorAll('.cover input')]) {
    control.disabled = state.busy;
  }
}

// An old result no longer matches once a choice changes.
function changed() {
  showOutcome('');
  refresh();
}

function showOutcome(kind, ...children) {
  $('outcome').className = `outcome ${kind}`;
  $('outcome').replaceChildren(...children);
}

function showResult(result) {
  if (result.status === 'done') {
    const open = el('button', { type: 'button', className: 'primary', textContent: 'Open in Word' });
    const folder = el('button', { type: 'button', textContent: 'Open folder' });
    open.addEventListener('click', () => portal.openInWord());
    folder.addEventListener('click', () => portal.openFolder());
    showOutcome('good',
      el('h2', { textContent: `Saved ${result.name}` }),
      el('p', { className: 'where', textContent: result.folder }),
      ...(result.finished ? [] : [el('p', { textContent: 'Page numbers still need updating. In Word, press Ctrl+A, then F9, and save.' })]),
      el('div', { className: 'actions' }, open, folder));
  } else if (result.status === 'problems') {
    showOutcome('bad',
      el('h2', { textContent: 'Not converted' }),
      el('p', { textContent: 'Fix this in the Markdown file, save it, and convert again.' }),
      el('ul', { className: 'problems' }, ...result.problems.map((problem) => el('li', {},
        ...(problem.file ? [el('span', { className: 'spot', textContent: problem.line ? `${problem.file}, line ${problem.line}` : problem.file })] : []),
        problem.message))));
  } else if (result.status === 'locked') {
    showOutcome('bad',
      el('h2', { textContent: `${result.name} is open in Word` }),
      el('p', { textContent: 'Close it in Word, then convert again.' }));
  } else {
    showOutcome('bad',
      el('h2', { textContent: 'Not converted' }),
      el('p', { textContent: result.message || 'The converter stopped without giving a reason.' }));
  }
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

async function convert(replace = false) {
  state.busy = true;
  refresh();
  const elapsed = el('p', { className: 'where', textContent: 'Long documents can take a while.' });
  showOutcome('', el('div', { className: 'progress' }), elapsed);

  let result;
  try {
    result = await portal.convert({ templateId: state.templateId, file: state.file.path, folder: state.folder, replace });
  } catch {
    result = { status: 'failed', message: 'The portal is not responding. Close this page and start it again from the shortcut.' };
  }
  state.busy = false;
  refresh();

  if (result.status === 'exists') {
    showOutcome('');
    if (await askToReplace(result)) return convert(true);
    $('convert').focus();
    return undefined;
  }
  showResult(result);
  return undefined;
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

$('convert').addEventListener('click', () => convert());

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
  state.blocked = Boolean(setup.problem);
  $('startup').hidden = !setup.problem;
  $('startup').textContent = setup.problem || '';
  showTemplates();
  refresh();
}

start();
