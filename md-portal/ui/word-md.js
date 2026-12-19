'use strict';

// The Word to Markdown tab, and switching between the two tabs. Uses el, $, setStep, explain and
// NOT_RESPONDING from app.js, and the portal functions described under "Word to Markdown" in README.md.

const wm = { file: null, folder: null, editor: null, busy: false, setup: null };

const WORD_STEPS = [
  { id: 'wm-setup', label: 'PowerShell', working: 'Checking…' },
  { id: 'wm-convert', label: 'Markdown files', working: 'Converting…' },
];

// ---------------------------------------------------------------- Tabs

function showTab(name) {
  const markdown = name === 'markdown';
  for (const [tab, chosen] of [[$('tab-word'), !markdown], [$('tab-markdown'), markdown]]) {
    tab.setAttribute('aria-selected', String(chosen));
    tab.tabIndex = chosen ? 0 : -1;
  }
  $('main').hidden = markdown;
  $('flow').hidden = markdown;
  $('word-md').hidden = !markdown;
  $('word-md-flow').hidden = !markdown;
  if (markdown) ensureWordMdSetup();
}

$('tab-word').addEventListener('click', () => showTab('word'));
$('tab-markdown').addEventListener('click', () => showTab('markdown'));
// Arrow keys move between tabs, as in any tab list.
for (const tab of [$('tab-word'), $('tab-markdown')]) {
  tab.addEventListener('keydown', (event) => {
    if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
    const other = tab.id === 'tab-word' ? $('tab-markdown') : $('tab-word');
    other.click();
    other.focus();
  });
}

// ---------------------------------------------------------------- Showing the choices

function outputFolder() {
  return wm.folder || wm.file?.folder || null;
}

function refreshWordMd() {
  if (wm.file) showPath($('docx-path'), wm.file.name, wm.file.folder);
  if (wm.folder) showPath($('md-folder-path'), wm.folder);
  else if (wm.file) showPath($('md-folder-path'), wm.file.folder, 'The Word document’s folder');
  else $('md-folder-path').replaceChildren(el('span', { className: 'none', textContent: 'Same folder as the Word document' }));
  $('use-source-folder').hidden = !(wm.file && wm.folder && wm.folder !== wm.file.folder);
  const stem = wm.file ? wm.file.name.replace(/\.docx$/i, '') : 'document';
  $('extract-note').textContent = $('extract-images').checked
    ? `Pictures are saved in ${stem}_media. An existing ${stem}_media folder is replaced as a whole, or removed if the document has no pictures.`
    : `No pictures are saved, and an existing ${stem}_media folder is left as it is.`;
  $('split-note').textContent = $('split-parts').checked
    ? `${stem}.md lists the parts, and each top-level heading starts a file in ${stem}_parts, as the Markdown to Word tab expects for a split document. An existing ${stem}_parts folder is replaced as a whole.`
    : `One Markdown file. An existing ${stem}_parts folder is left as it is.`;
  // A document typed into a posted template by hand is read with that template, so its cover values reach the
  // frontmatter. The list keeps the engineer's choice while the templates stay the same.
  const posted = state.templates.filter((template) => template.posted);
  const list = $('docx-template');
  if (list.options.length !== posted.length + 1) {
    const chosen = list.value;
    list.replaceChildren(el('option', { value: '', textContent: 'None' }),
      ...posted.map((template) => el('option', { value: template.id, textContent: template.name })));
    list.value = posted.some((template) => template.id === chosen) ? chosen : '';
  }
  $('docx-template-note').textContent = list.value
    ? 'The cover, header and footer values are read into the frontmatter, and the template\u2019s guidance is pointed out.'
    : 'Choose the template if the Word document was typed into one, so its cover values are kept.';
  $('docx-hint').textContent = wm.file ? '' : 'Choose a Word document first.';
  $('convert-docx').disabled = wm.busy || !wm.file;
  $('convert-docx').textContent = wm.busy ? 'Converting…' : 'Convert';
  for (const control of [$('choose-docx'), $('choose-md-folder'), $('use-source-folder'), $('extract-images'), $('split-parts'), $('docx-template')]) control.disabled = wm.busy;
}

function drawWordSteps() {
  $('word-md-steps').replaceChildren(...WORD_STEPS.map((step) => el('li', { className: 'step', id: `step-${step.id}`, dataset: { working: step.working } },
    el('span', { className: 'mark', ariaHidden: 'true' }),
    el('span', {},
      el('span', { className: 'label', textContent: step.label }),
      el('span', { className: 'state', textContent: 'Waiting' })))));
}

function wordOutcome(kind, ...children) {
  $('word-md-outcome').className = `outcome ${kind}`;
  $('word-md-outcome').replaceChildren(...children);
}

// ---------------------------------------------------------------- Running

// Remembers a success. After a failure, the next call tries again.
function ensureWordMdSetup() {
  wm.setup ??= (async () => {
    startStep('wm-setup');
    let setup;
    try {
      setup = await portal.checkWordMdSetup();
    } catch (error) {
      setup = { ok: false, message: explain(error) };
    }
    setStep('wm-setup', setup.ok ? 'good' : 'bad', setup.ok ? 'Installed' : 'Not ready');
    if (!setup.ok) {
      wm.setup = null;
      wordOutcome('bad', el('h2', { textContent: setup.message || 'The Word to Markdown converter is not ready.' }));
    }
    return setup;
  })();
  return wm.setup;
}

function askToReplaceSet(result) {
  $('replace-set-text').textContent = `These are already in ${result.folder}. Replacing them cannot be undone.`;
  $('replace-set-items').replaceChildren(...result.items.map((item) => el('li', {
    textContent: !item.folder ? `${item.name} (will be replaced)`
      : item.name.endsWith('_parts') ? `${item.name} (will be replaced as a whole)`
        : `${item.name} (will be replaced, or removed if the document has no pictures)`,
  })));
  const dialog = $('replace-set');
  dialog.returnValue = 'cancel';
  dialog.showModal();
  return new Promise((resolve) => {
    dialog.addEventListener('close', () => resolve(dialog.returnValue === 'replace'), { once: true });
  });
}

async function convertDocx() {
  wm.busy = true;
  refreshWordMd();
  setStep('wm-convert', '', 'Waiting');
  wordOutcome('');
  try {
    const setup = await ensureWordMdSetup();
    if (!setup.ok) return;
    const job = { file: wm.file.path, folder: outputFolder(), extractImages: $('extract-images').checked, split: $('split-parts').checked,
      templateId: $('docx-template').value || null };
    let result = await runWordStep(() => portal.convertToMarkdown({ ...job, replace: false }));
    // The server asks again if something new appeared while the question was open or while converting.
    while (result.exists) {
      setStep('wm-convert', 'warn', 'Waiting for your answer');
      if (!await askToReplaceSet(result)) {
        setStep('wm-convert', 'warn', 'Kept the existing files');
        wordOutcome('warn', el('h2', { textContent: 'Nothing was changed' }),
          el('p', { textContent: 'The existing files were kept. Choose another folder, or convert again to replace them.' }),
          ...backupNotes(result.backups));
        return;
      }
      const confirmed = result.items.map((item) => item.name);
      result = await runWordStep(() => portal.convertToMarkdown({ ...job, replace: true, confirmed }));
    }
    if (!result.ok) {
      setStep('wm-convert', 'bad', 'Not saved');
      wordOutcome('bad', el('h2', { textContent: result.message || 'The converter stopped without giving a reason.' }));
      return;
    }
    setStep('wm-convert', result.warnings?.length ? 'warn' : 'good', result.warnings?.length ? `Saved, with ${result.warnings.length === 1 ? 'a note' : `${result.warnings.length} notes`}` : 'Saved');
    showConverted(result);
  } finally {
    wm.busy = false;
    refreshWordMd();
    $('convert-docx').focus({ preventScroll: true });
  }
}

async function runWordStep(action) {
  startStep('wm-convert');
  try {
    return await action();
  } catch (error) {
    return { ok: false, message: explain(error) };
  }
}

// ---------------------------------------------------------------- Results

function showConverted(result) {
  const files = [result.markdown, result.reviewFile];
  if (result.media) files.push(`${result.media} (pictures)`);
  if (result.parts) files.push(`${result.parts} (one file per section)`);
  const notes = [];
  if (!result.media && !result.mediaLeftInPlace && $('extract-images').checked) notes.push('The document has no pictures to save.');
  if (result.mediaLeftInPlace) notes.push('Extract images was off, so the existing picture folder was left as it was. The Markdown does not link to it.');
  if (result.partsLeftInPlace) notes.push(`Split was off, so the existing ${result.markdown.replace(/\.md$/, '')}_parts folder was left as it was. ${result.markdown} no longer lists it.`);
  const actions = [];
  if (wm.editor) {
    const open = el('button', { type: 'button', className: 'primary', textContent: `Open in ${wm.editor}` });
    open.addEventListener('click', () => wordAttempt(() => portal.openMarkdown(result.resultId)));
    actions.push(open);
  }
  const folder = el('button', { type: 'button', textContent: 'Open folder' });
  folder.addEventListener('click', () => wordAttempt(() => portal.openMarkdownFolder(result.resultId)));
  actions.push(folder);
  // Selects the new Markdown on the other tab, as Browse would. The engineer still chooses the template and
  // where to save, and the usual check and question about replacing a Word file still come first.
  const back = el('button', { type: 'button', textContent: 'Convert back to Word' });
  back.addEventListener('click', async () => {
    const file = await wordAttempt(() => portal.useMarkdownResult(result.resultId));
    if (!file) return;
    showTab('word');
    useFile(file);
    $('choose-file').focus();
  });
  actions.push(back);
  wordOutcome('good',
    el('h2', { textContent: `Saved ${result.markdown}` }),
    el('p', { className: 'where', textContent: result.folder }),
    el('ul', { className: 'saved' }, ...files.map((name) => el('li', { textContent: name }))),
    ...notes.map((text) => el('p', { textContent: text })),
    ...(result.warnings?.length ? [
      el('h3', { className: 'notes-title', textContent: 'Check these in the Markdown. The conversion still worked.' }),
      el('ul', { className: 'notes' }, ...result.warnings.map((text) => el('li', { textContent: text }))),
    ] : []),
    ...backupNotes(result.backups),
    el('div', { className: 'actions' }, ...actions));
}

// A backup folder is left only when an earlier conversion stopped part way. It may hold the only copy of
// the files it replaced, so it is never removed without asking.
function backupNotes(backups = []) {
  return backups.map((backup) => {
    const remove = el('button', { type: 'button', textContent: 'Remove it' });
    const note = el('p', { className: 'backup' },
      'An earlier conversion did not finish and left its backup here. Check it before removing it: ',
      el('span', { className: 'where', textContent: backup.path }), ' ', remove);
    remove.addEventListener('click', async () => {
      try {
        await portal.removeBackup(backup.id);
        note.replaceChildren(`Removed ${backup.name}.`);
      } catch (error) {
        note.append(el('span', { className: 'where', textContent: ` ${explain(error)}` }));
      }
    });
    return note;
  });
}

async function wordAttempt(action) {
  try {
    return await action();
  } catch (error) {
    wordOutcome('bad', el('h2', { textContent: explain(error) }));
    return null;
  }
}

async function wordPick(button, action) {
  wm.busy = true;
  refreshWordMd();
  const picked = await wordAttempt(action);
  wm.busy = false;
  refreshWordMd();
  button.focus();
  return picked;
}

// ---------------------------------------------------------------- Buttons

$('choose-docx').addEventListener('click', async () => {
  const file = await wordPick($('choose-docx'), () => portal.chooseWordFile());
  if (!file) return;
  wm.file = file;
  setStep('wm-convert', '', 'Waiting');
  wordOutcome('');
  refreshWordMd();
});

$('choose-md-folder').addEventListener('click', async () => {
  const folder = await wordPick($('choose-md-folder'), () => portal.chooseMarkdownFolder());
  if (!folder) return;
  wm.folder = folder;
  refreshWordMd();
});

$('use-source-folder').addEventListener('click', async () => {
  const folder = await wordAttempt(() => portal.useSourceFolder(wm.file.path));
  if (!folder) return;
  wm.folder = folder;
  refreshWordMd();
  $('choose-md-folder').focus();
});

$('extract-images').addEventListener('change', refreshWordMd);
$('split-parts').addEventListener('change', refreshWordMd);
$('docx-template').addEventListener('change', refreshWordMd);
$('convert-docx').addEventListener('click', convertDocx);

// Called by app.js with the result of start(), or picked up here if app.js got it first.
window.startWordMd = (setup) => {
  wm.editor = setup.editor;
  wm.folder = setup.wordMd?.folder || null;
  refreshWordMd();
};

drawWordSteps();
refreshWordMd();
if (window.portalSetup) window.startWordMd(window.portalSetup);
