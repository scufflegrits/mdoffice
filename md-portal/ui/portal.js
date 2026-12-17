'use strict';

// The functions app.js uses to reach the Python server. See README.md.
// Opened straight from disk there is no server, so the pretend one is loaded instead.

// A problem the server explains in plain words, as opposed to the server not answering.
class PortalError extends Error {}

if (location.protocol === 'file:') {
  document.write('<script src="mock.js"><\/script>');
} else {
  const key = new URLSearchParams(location.search).get('key') || '';

  const call = async (action, values = {}) => {
    const reply = await fetch(`/api/${action}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-Portal-Key': key },
      body: JSON.stringify(values),
    });
    const { result, error } = await reply.json();
    if (error) throw new PortalError(error);
    return result;
  };

  // A step that fails for a known reason is a normal result, not a broken portal.
  const step = async (action, values) => {
    try {
      return await call(action, values);
    } catch (error) {
      if (error instanceof PortalError) return { ok: false, message: error.message };
      throw error;
    }
  };

  window.portal = {
    async start() {
      const setup = await call('start');
      for (const template of setup.templates) template.cover += `?key=${encodeURIComponent(key)}`;
      return setup;
    },
    rememberTemplate: (templateId) => call('rememberTemplate', { templateId }),
    chooseFile: () => call('chooseFile'),
    useExample: () => call('useExample'),
    chooseFolder: () => call('chooseFolder'),
    checkSetup: () => step('checkSetup'),
    checkMarkdown: (job) => step('checkMarkdown', job),
    releaseDiagrams: (diagramId) => step('releaseDiagrams', { diagramId }),
    createWord: (job) => step('createWord', job),
    updatePages: (resultId) => step('updatePages', { resultId }),
    openInWord: (resultId) => call('openInWord', { resultId }),
    openFolder: (resultId) => call('openFolder', { resultId }),
    openProblem: (index) => call('openProblem', { index }),
    chooseWordFile: () => call('chooseWordFile'),
    chooseMarkdownFolder: () => call('chooseMarkdownFolder'),
    useSourceFolder: (file) => call('useSourceFolder', { file }),
    checkWordMdSetup: () => step('checkWordMdSetup'),
    convertToMarkdown: (job) => step('convertToMarkdown', job),
    removeBackup: (backupId) => call('removeBackup', { backupId }),
    openMarkdown: (resultId) => call('openMarkdown', { resultId }),
    openMarkdownFolder: (resultId) => call('openMarkdownFolder', { resultId }),
    useMarkdownResult: (resultId) => call('useMarkdownResult', { resultId }),
    quit: () => call('quit'),
  };
}
