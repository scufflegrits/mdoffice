'use strict';

// Pretends to be the Python server, so the page can be tried by opening index.html from disk.
// portal.js loads this file only then. The real portal never uses it.
// Nothing here reads, converts or saves a file.

window.portal = (() => {
  const docs = 'C:\\Users\\you\\Documents';
  const files = [
    ['install-server.md', `${docs}\\Server Installation`],
    ['quarterly-report.md', `${docs}\\Reports\\2026`],
    ['service request intake (draft 2).md', 'S:\\Engineering\\Shared Documents\\Service Desk\\Work in progress'],
  ];
  const folders = [`${docs}\\Word files`, `${docs}\\Server Installation`, 'S:\\Engineering\\For review'];
  const wordFiles = [
    ['Network change request.docx', `${docs}\\Reviews`],
    ['Site survey (returned with comments).docx', 'S:\\Engineering\\Shared Documents\\Surveys'],
  ];
  const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });
  const say = (text) => { document.getElementById('mock-note').textContent = text; };
  let lastMarkdown = null; // The Markdown the last Word to Markdown conversion pretended to save.

  const bar = document.createElement('div');
  bar.innerHTML = `
    <style>
      #mock { display: flex; flex-wrap: wrap; gap: .25rem 1rem; align-items: center;
        padding: .625rem 2rem; background: #2b2418; color: #fbe9c0; font-size: .875rem; }
      #mock select { min-height: 2rem; font: inherit; }
      #mock-picker button { display: block; width: 100%; height: auto; margin-top: .5rem; text-align: left; white-space: normal; overflow-wrap: anywhere; }
      #mock-picker p { margin-bottom: .75rem; color: var(--soft); }
    </style>
    <div id="mock">
      <strong>Prototype: nothing is converted or saved.</strong>
      <label>Pretend that
        <select id="mock-scenario">
          <option value="done">it works</option>
          <option value="unfinished">it works, but page numbers need updating</option>
          <option value="exists">the Word file already exists</option>
          <option value="problem">the Markdown has problems</option>
          <option value="review">the review sidecar is missing</option>
          <option value="long">the document is very long</option>
          <option value="locked">the Word file is open in Word</option>
          <option value="missing">PowerShell is not installed</option>
          <option value="notes">Word to Markdown: the converter has notes</option>
          <option value="leftover">Word to Markdown: an earlier conversion left a backup</option>
          <option value="publish">Word to Markdown: a file cannot be replaced</option>
        </select>
      </label>
      <span id="mock-note" role="status"></span>
    </div>
    <dialog id="mock-picker" aria-labelledby="mock-title">
      <h2 id="mock-title"></h2>
      <p>The real portal opens the normal Windows window here.</p>
      <div id="mock-choices"></div>
    </dialog>`;
  document.body.prepend(bar);

  const scenario = document.getElementById('mock-scenario');
  // PowerShell is checked when the page opens, so that choice has to start the page again.
  const atStart = location.hash === '#missing' ? 'missing' : 'done';
  scenario.value = atStart;
  scenario.addEventListener('change', () => {
    if ((scenario.value === 'missing') === (atStart === 'missing')) {
      say('Click Convert or Check again to see it.');
      return;
    }
    location.hash = scenario.value === 'missing' ? 'missing' : '';
    location.reload();
  });

  function pick(title, choices) {
    const dialog = document.getElementById('mock-picker');
    let chosen = null;
    document.getElementById('mock-title').textContent = title;
    document.getElementById('mock-choices').replaceChildren(...choices.map(([label, value]) => {
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = label;
      button.addEventListener('click', () => { chosen = value; dialog.close(); });
      return button;
    }));
    dialog.showModal();
    return new Promise((resolve) => { dialog.addEventListener('close', () => resolve(chosen), { once: true }); });
  }

  return {
    async start() {
      return {
        templates: [
          { id: 'report', name: 'Operations Report', cover: '../templates/operations-report/cover.svg', supplement: true },
          { id: 'guide', name: 'Procedure Guide', cover: '../templates/procedure-guide/cover.svg' },
          { id: 'memo', name: 'Technical Memo', cover: '../templates/technical-memo/cover.svg' },
        ],
        rememberedTemplateId: null,
        editor: 'VS Code',
        wordMd: { folder: null },
      };
    },
    async rememberTemplate() { /* The real server saves it. */ },
    chooseFile: () => pick('Choose a Markdown file', files.map(([name, folder]) => [`${folder}\\${name}`, { name, folder, path: `${folder}\\${name}` }])),
    useExample: async () => ({ name: 'sample.md', folder: 'C:\\Tools\\testdocs', path: 'C:\\Tools\\testdocs\\sample.md' }),
    chooseFolder: () => pick('Choose a folder', folders.map((folder) => [folder, folder])),
    async checkSetup() {
      await wait(700);
      return scenario.value === 'missing'
        ? { ok: false, message: 'PowerShell 7 was not found on this PC. Install it, then try again.' }
        : { ok: true };
    },
    async checkMarkdown({ templateId, supplement, noReviewFile }) {
      await wait(scenario.value === 'long' ? 9000 : 1200);
      if (scenario.value === 'review' && !noReviewFile) return { ok: false, reviewFileMissing: true, message: 'No review sidecar was found: sample.review.yaml.' };
      if (scenario.value !== 'problem' && !(templateId === 'report' && supplement)) return { ok: true };
      if (scenario.value !== 'problem') return { ok: true, supplement: 'Uses the template supplement, which overrides the styles Note; adds the styles GroupDivider; adds a style for horizontalLine.' };
      return {
        ok: false,
        problems: [
          { line: 18, message: 'This row has 4 cells, but the table header has 3.' },
          { line: 42, message: "No table, figure or heading is named 'required-port'. Did you mean 'required-ports'?" },
          { line: 97, message: "The image 'images/login.png' was not found." },
        ],
      };
    },
    async createWord({ file, folder, replace }) {
      await wait(1200);
      const name = file.split('\\').pop().replace(/\.md$/i, '.docx');
      if (scenario.value === 'locked') return { ok: false, message: `${name} is open in Word. Close it, then convert again.` };
      if (scenario.value === 'exists' && !replace) return { ok: false, exists: true, name, folder };
      return { ok: true, name, folder, resultId: 'example' };
    },
    async updatePages() {
      await wait(900);
      return { ok: scenario.value !== 'unfinished' };
    },
    chooseWordFile: () => pick('Choose a Word document', wordFiles.map(([name, folder]) => [`${folder}\\${name}`, { name, folder, path: `${folder}\\${name}` }])),
    chooseMarkdownFolder: () => pick('Choose where to save the Markdown files', folders.map((folder) => [folder, folder])),
    useSourceFolder: async (file) => file.slice(0, file.lastIndexOf('\\')),
    async checkWordMdSetup() {
      await wait(600);
      return scenario.value === 'missing'
        ? { ok: false, message: 'PowerShell 7 was not found on this PC. Install it, then try again.' }
        : { ok: true };
    },
    async convertToMarkdown({ file, folder, extractImages, split, replace }) {
      await wait(scenario.value === 'long' ? 9000 : 1500);
      const stem = file.split('\\').pop().replace(/\.docx$/i, '');
      const backups = scenario.value === 'leftover'
        ? [{ id: 'old', name: `.word-md-backup-${stem}-20261215-170412`, path: `${folder}\\.word-md-backup-${stem}-20261215-170412` }]
        : [];
      if (scenario.value === 'exists' && !replace) {
        const items = [{ name: `${stem}.md`, folder: false }, { name: `${stem}.review.yaml`, folder: false }];
        if (extractImages) items.push({ name: `${stem}_media`, folder: true });
        if (split) items.push({ name: `${stem}_parts`, folder: true });
        return { ok: false, exists: true, items, folder, backups };
      }
      if (scenario.value === 'publish') {
        return { ok: false, message: `The new files could not be put in place (Access is denied: ${folder}\\${stem}.md). The old ones were left as they were.` };
      }
      lastMarkdown = { name: `${stem}.md`, folder, path: `${folder}\\${stem}.md` };
      return {
        ok: true, resultId: 'example-md', folder, markdown: `${stem}.md`, reviewFile: `${stem}.review.yaml`,
        media: extractImages ? `${stem}_media` : null, mediaLeftInPlace: false,
        parts: split ? `${stem}_parts` : null, partsLeftInPlace: false, backups,
        warnings: scenario.value === 'notes' ? [
          "Cover: the release still shows its placeholder. Set 'release' in the frontmatter.",
          "Comment 4 by Morgan Lee could not be matched to the Markdown. Its text is kept in the review sidecar without an anchor.",
        ] : [],
      };
    },
    async removeBackup() { say('The backup folder would be removed now.'); },
    async openMarkdown() { say('VS Code would open the Markdown file now.'); },
    async openMarkdownFolder() { say('The folder would open now, with the Markdown file selected.'); },
    async useMarkdownResult() { return lastMarkdown; },
    async openProblem(index) { say(`VS Code would open the file at problem ${index + 1} now.`); },
    async openInWord() { say('Word would open the file now.'); },
    async openFolder() { say('The folder would open now.'); },
    async quit() { /* The real server stops here. */ },
  };
})();
