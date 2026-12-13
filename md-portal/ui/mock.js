'use strict';

// PROTOTYPE ONLY. Pretends to be the Python server so the page can be tried without it.
// Nothing here reads, converts or saves a file.

const portal = (() => {
  const docs = 'C:\\Users\\you\\Documents';
  const files = [
    ['install-server.md', `${docs}\\Server Installation`],
    ['quarterly-report.md', `${docs}\\Reports\\2026`],
    ['service request intake (draft 2).md', 'S:\\Engineering\\Shared Documents\\Service Desk\\Work in progress'],
  ];
  const folders = [`${docs}\\Word files`, `${docs}\\Server Installation`, 'S:\\Engineering\\For review'];
  const wait = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });
  const say = (text) => { document.getElementById('mock-note').textContent = text; };

  const bar = document.createElement('div');
  bar.innerHTML = `
    <style>
      #mock { position: fixed; inset: auto 0 0 0; display: flex; flex-wrap: wrap; gap: .25rem 1rem; align-items: center;
        padding: .625rem 2rem; background: #2b2418; color: #fbe9c0; font-size: .875rem; }
      #mock select { min-height: 2rem; font: inherit; }
      #mock-picker button { display: block; width: 100%; height: auto; margin-top: .5rem; text-align: left; white-space: normal; overflow-wrap: anywhere; }
      #mock-picker p { margin-bottom: .75rem; color: var(--soft); }
    </style>
    <div id="mock">
      <strong>Prototype: nothing is converted or saved.</strong>
      <label>When I click Convert, pretend that
        <select id="mock-scenario">
          <option value="done">it works</option>
          <option value="unfinished">it works, but page numbers need updating</option>
          <option value="exists">the Word file already exists</option>
          <option value="problem">the Markdown has a mistake</option>
          <option value="locked">the Word file is open in Word</option>
          <option value="missing">PowerShell is not installed</option>
        </select>
      </label>
      <span id="mock-note" role="status"></span>
    </div>
    <dialog id="mock-picker" aria-labelledby="mock-title">
      <h2 id="mock-title"></h2>
      <p>The real portal opens the normal Windows window here.</p>
      <div id="mock-choices"></div>
    </dialog>`;
  document.body.append(bar);

  const scenario = document.getElementById('mock-scenario');
  const problem = () => (scenario.value === 'missing'
    ? 'PowerShell 7 was not found on this PC. Install it, then start the portal again.' : null);
  scenario.addEventListener('change', () => {
    // Only the startup message needs the page to load again.
    const banner = document.getElementById('startup');
    if (Boolean(problem()) === banner.hidden) start();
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
          { id: 'report', name: 'Operations Report', cover: 'sample-covers/operations-report.svg' },
          { id: 'guide', name: 'Procedure Guide', cover: 'sample-covers/procedure-guide.svg' },
          { id: 'memo', name: 'Technical Memo', cover: 'sample-covers/technical-memo.svg' },
        ],
        lastTemplateId: state.templateId,
        problem: problem(),
      };
    },
    chooseFile: () => pick('Choose a Markdown file', files.map(([name, folder]) => [`${folder}\\${name}`, { name, folder, path: `${folder}\\${name}` }])),
    chooseFolder: () => pick('Choose a folder', folders.map((folder) => [folder, folder])),
    async convert({ file, folder, replace }) {
      await wait(1800);
      const source = file.split('\\').pop();
      const name = source.replace(/\.md$/i, '.docx');
      switch (scenario.value) {
        case 'exists': return replace ? { status: 'done', name, folder, finished: true } : { status: 'exists', name, folder };
        case 'unfinished': return { status: 'done', name, folder, finished: false };
        case 'locked': return { status: 'locked', name };
        case 'problem': return {
          status: 'problems',
          problems: [{ file: source, line: 42, message: "No table, figure or heading is named 'required-port'. Did you mean 'required-ports'?" }],
        };
        default: return { status: 'done', name, folder, finished: true };
      }
    },
    async openInWord() { say('Word would open the file now.'); },
    async openFolder() { say('The folder would open now.'); },
    async quit() { /* The real server stops here. */ },
  };
})();
