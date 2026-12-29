// Compact menu bars share the existing toolbar commands and editor actions.
export function installWorkspaceMenus(editors, currentView) {
  // Icons keep the compact toolbar legible while titles retain the command names.
  const icons = {
    undo: 'M9 7 4 12l5 5M4 12h10a6 6 0 0 1 6 6',
    redo: 'm15 7 5 5-5 5m5-5H10a6 6 0 0 0-6 6',
    insertUnorderedList: 'M8 6h13M8 12h13M8 18h13M3 6h1M3 12h1M3 18h1',
    insertOrderedList: 'M9 6h12M9 12h12M9 18h12M3 4h2v4M3 11c3-2 4 1 1 3l-1 1h3M3 18h3l-2 2h2',
    indent: 'M3 5h18M11 10h10M11 14h10M3 19h18M3 9l4 3-4 3',
    outdent: 'M3 5h18M11 10h10M11 14h10M3 19h18M7 9l-4 3 4 3',
    link: 'M10 8 7 8a4 4 0 0 0 0 8h3m4-8h3a4 4 0 0 1 0 8h-3m-6-4h8',
    table: 'M3 4h18v16H3zM3 9h18M3 14h18M9 4v16m6-16v16',
    image: 'M3 4h18v16H3zM3 16l5-5 4 4 3-3 6 6M16 8h.01',
    removeFormat: 'M5 5l14 14M8 6h12M14 6l-4 12M5 18h8',
    insertHorizontalRule: 'M3 12h18',
  };
  for (const button of document.querySelectorAll('#word-toolbar button[data-command], #word-toolbar button[data-action], #sheet-toolbar button[data-action="image"]')) {
    const icon = icons[button.dataset.command || button.dataset.action];
    if (!icon) continue;
    const label = button.title || button.textContent.trim();
    button.setAttribute('aria-label', label);
    button.classList.add('workspace-icon-command');
    button.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${icon}"/></svg>`;
  }
  const menus = {
    word: {
      File: [['Open…', '#open-button'], ['Save', '#save-button'], ['Save as…', '#save-as-button'], ['Print', '#print-button']],
      Edit: [['Undo', '#word-toolbar [data-command="undo"]'], ['Redo', '#word-toolbar [data-command="redo"]'], ['Find and replace…', '@find']],
      Insert: [['Link', '#word-toolbar [data-action="link"]'], ['Table', '#word-toolbar [data-action="table"]'], ['Image', '#word-toolbar [data-action="image"]'], ['Horizontal line', '#word-toolbar [data-command="insertHorizontalRule"]']],
      Format: [['Clear formatting', '#word-toolbar [data-command="removeFormat"]'], ['Page setup', '@word-setup']],
      Tools: [['Word count', '@count'], ['Find and replace…', '@find']],
    },
    sheet: {
      File: [['Open…', '#open-button'], ['Save', '#save-button'], ['Save as…', '#save-as-button'], ['Print', '#print-button']],
      Edit: [['Find and replace…', '@find'], ['Clear selected cells', '#sheet-toolbar [data-action="clear-cell"]'], ['Clear colours', '#sheet-toolbar [data-action="clear-colors"]']],
      Insert: [['Image in cell', '#sheet-toolbar [data-action="image"]'], ['Add 100 rows', '#sheet-toolbar [data-action="add-rows"]'], ['Add 10 columns', '#sheet-toolbar [data-action="add-columns"]']],
      Data: [['Sort selection A → Z', '@sort-up'], ['Sort selection Z → A', '@sort-down'], ['Find and replace…', '@find']],
      Format: [['Clear colours', '#sheet-toolbar [data-action="clear-colors"]']],
    },
    image: {
      File: [['Open…', '#open-button'], ['Save', '#save-button'], ['Save as…', '#save-as-button'], ['Print', '#print-button']],
      Edit: [['Undo', '#image-toolbar [data-action="image-undo"]'], ['Redo', '#image-toolbar [data-action="image-redo"]']],
      Image: [['Resize / Scale', '#image-toolbar [data-action="image-resize"]'], ['Adjustments…', '#image-toolbar [data-action="image-adjustments"]'], ['Histogram…', '#image-histogram-open'], ['Fit canvas', '#image-toolbar [data-workspace-action="image-fit"]']],
      Layer: [['New layer', '[data-action="image-new-layer"]'], ['Merge down', '[data-action="image-merge-down"]'], ['Flatten image', '[data-action="image-flatten"]']],
    },
  };
  const dialog = document.querySelector('#workspace-dialog');
  const find = document.querySelector('#workspace-find');
  const replace = document.querySelector('#workspace-replace');
  const matchCase = document.querySelector('#workspace-case');
  const result = document.querySelector('#workspace-result');
  let searchView = 'word';
  function closeMenus() {
    document.querySelectorAll('.workspace-menu-list').forEach((menu) => { menu.hidden = true; });
    document.querySelectorAll('.workspace-menu-toggle').forEach((button) => button.setAttribute('aria-expanded', 'false'));
  }
  function openFind(view) {
    searchView = view;
    document.querySelector('#workspace-dialog-description').textContent = view === 'word' ? 'Search the document body.' : 'Search values and formulas in the current sheet.';
    result.textContent = '';
    dialog.showModal();
    find.focus();
    find.select();
  }
  function run(view, action) {
    if (action === '@find') return openFind(view);
    if (action === '@count') {
      window.alert(editors.word.workspaceCount());
      return;
    }
    if (action === '@word-setup') {
      const panel = document.querySelector('#word-toolbar .toolbar-disclosure');
      panel.open = true;
      panel.querySelector('select').focus();
      return;
    }
    if (action.startsWith('@sort-')) {
      const message = editors.sheet.workspaceSort(action === '@sort-down');
      window.alert(message);
      return;
    }
    const target = document.querySelector(action);
    if (target && !target.disabled) target.click();
  }
  for (const host of document.querySelectorAll('[data-workspace-menus]')) {
    const view = host.dataset.workspaceMenus;
    host.setAttribute('role', 'navigation');
    host.setAttribute('aria-label', view + ' menus');
    for (const [title, entries] of Object.entries(menus[view])) {
      const group = document.createElement('div');
      group.className = 'workspace-menu';
      const toggle = document.createElement('button');
      toggle.type = 'button';
      toggle.className = 'workspace-menu-toggle';
      toggle.textContent = title;
      toggle.setAttribute('aria-expanded', 'false');
      const list = document.createElement('div');
      list.className = 'workspace-menu-list';
      list.hidden = true;
      list.addEventListener('mousedown', (event) => {
        if (view === 'word' && event.target.closest('button')) event.preventDefault();
      });
      for (const [label, action] of entries) {
        const item = document.createElement('button');
        item.type = 'button';
        item.textContent = label;
        item.addEventListener('click', () => { closeMenus(); run(view, action); });
        list.append(item);
      }
      toggle.addEventListener('click', () => {
        const wasOpen = !list.hidden;
        closeMenus();
        list.hidden = wasOpen;
        toggle.setAttribute('aria-expanded', String(!wasOpen));
      });
      group.append(toggle, list);
      host.append(group);
    }
  }
  document.addEventListener('click', (event) => { if (!event.target.closest('.workspace-menu')) closeMenus(); });
  document.addEventListener('click', (event) => {
    const panel = document.querySelector('#word-toolbar .toolbar-disclosure');
    if (panel.open && !panel.contains(event.target) && !event.target.closest('.workspace-menu')) panel.open = false;
  });
  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape') closeMenus();
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'f' && !dialog.open) {
      const view = currentView();
      if (view === 'word' || view === 'sheet') { event.preventDefault(); closeMenus(); openFind(view); }
    }
  });
  document.querySelector('#workspace-close').addEventListener('click', () => dialog.close());
  dialog.addEventListener('close', () => { if (searchView === 'word') editors.word.workspaceClearFind(); });
  document.querySelector('#workspace-find-form').addEventListener('submit', (event) => {
    event.preventDefault();
    result.textContent = editors[searchView].workspaceFind(find.value, matchCase.checked);
  });
  for (const [id, all] of [['workspace-replace-one', false], ['workspace-replace-all', true]]) {
    document.getElementById(id).addEventListener('click', () => {
      if (!find.value) { find.focus(); return; }
      result.textContent = editors[searchView].workspaceReplace(find.value, replace.value, matchCase.checked, all);
    });
  }
  document.querySelector('[data-workspace-action="image-fit"]').addEventListener('click', () => {
    const stage = document.querySelector('#image-stage');
    const viewport = document.querySelector('.image-stage-scroll');
    const zoom = document.querySelector('#image-zoom');
    const scale = Math.min((viewport.clientWidth - 56) / stage.width, (viewport.clientHeight - 56) / stage.height);
    zoom.querySelector('[data-fit]')?.remove();
    const value = Math.max(.01, Math.min(2, Math.floor(scale * 100) / 100));
    const option = new Option(`Fit (${Math.round(value * 100)}%)`, String(value));
    option.dataset.fit = 'true';
    zoom.append(option);
    zoom.value = option.value;
    zoom.dispatchEvent(new Event('change'));
  });
}
