// The Bible Manager and Preferences share the same upload and paste workflow.
(() => {
  'use strict';
  const byId = id => document.getElementById(id);
  const input = byId('fileInput');
  const zone = byId('uploadZone');
  const customButton = byId('importCustomButton');
  const code = byId('customAbbrev');
  const paste = byId('customJson');
  let pickerCode = '';
  let busy = false;

  function show(status, kind, message) {
    const line = document.createElement('div');
    line.className = 'status-msg msg-' + kind;
    line.textContent = message;
    status.replaceChildren(line);
  }

  // A stalled read or conversion must not start a save after the user retries.
  // Once a save has started, a missing reply leaves its outcome unknown.
  async function waitFor(promise, message) {
    let timer;
    try {
      return await Promise.race([
        promise,
        new Promise((_, reject) => {
          timer = setTimeout(() => reject(new Error(message)), 60000);
        }),
      ]);
    } finally {
      clearTimeout(timer);
    }
  }

  // Match BibleDB.loadFromJSON. In particular, an unusable first verse can
  // hide an entire saved file from get-installed-versions on the next launch.
  function usable(row) {
    const b = Number(row?.b), c = Number(row?.c), v = Number(row?.v);
    return Number.isInteger(b) && b >= 1 && b <= 66 &&
      Number.isInteger(c) && c >= 1 && Number.isInteger(v) && v >= 1 &&
      typeof row.t === 'string' && row.t.trim().length > 0;
  }

  function prepareBooks(data) {
    const list = Array.isArray(data) ? data :
      [data?.books, data?.verses, data?.data, data?.results].find(Array.isArray);
    if (!list) return;
    const nested = data?.books === list;
    // The desktop converter prefers "book" to "b" and uses parseInt.
    // Keep numeric IDs authoritative even if a row also says "1 John".
    for (const [index, row] of list.entries()) {
      if (!row || typeof row !== 'object') continue;
      if (!nested && usable(row)) {
        list[index] = { b: row.b, c: row.c, v: row.v, t: row.t };
        continue;
      }
      const ids = [row.book, row.b, nested ? row.number : undefined, row.book_number, row.bookNumber];
      if (ids.every(id => id === undefined)) continue;
      const number = ids.find(id => /^\d+$/.test(String(id).trim()));
      if (number === undefined) {
        throw new Error('Choose a JSON file with numeric book IDs (1–66).');
      }
      row.book = number;
    }
    return nested ? undefined : list.length;
  }

  async function runImport(file, selectedCode = '') {
    if (busy) return;
    const status = byId(file ? 'uploadStatus' : 'customStatus');
    const api = window.electronAPI;
    const customCode = code.value.trim();
    const abbrev = (selectedCode || customCode ||
      (file ? file.name.replace(/\.json$/i, '').replace(/[^a-z0-9]/gi, '').slice(0, 8) : '')).toUpperCase();
    busy = input.disabled = customButton.disabled = true;
    zone.setAttribute('aria-disabled', 'true');
    show(status, 'info', 'Processing…');
    try {
      if (!/^[A-Z0-9]{1,10}$/.test(abbrev)) {
        throw new Error('Enter a custom abbreviation using 1–10 letters (A–Z) or digits.');
      }
      if (typeof api?.importTranslation !== 'function') {
        throw new Error('Bible import is unavailable. Reopen AnchorCast and try again.');
      }
      const raw = file ? await waitFor(file.text(), 'Reading the file timed out. Try a local copy.') : paste.value;
      if (!raw.trim()) throw new Error(file ? 'The file is empty.' : 'Paste JSON data first.');
      let data;
      try {
        data = JSON.parse(raw.replace(/^\uFEFF/, ''));
      } catch {
        throw new Error('Invalid JSON. Choose a Bible JSON file or check the pasted text.');
      }
      let rowCount;
      if (api.flattenBibleJson) {
        rowCount = prepareBooks(data);
        const flat = await waitFor(api.flattenBibleJson(data), 'Converting the Bible file timed out. No data was saved.');
        if (!flat?.success) throw new Error(flat?.error || 'Could not convert this Bible file.');
        data = flat.data;
      }
      const verses = Array.isArray(data) ? data.filter(usable) : [];
      if (!verses.length) throw new Error('No usable verses found. Check the book, chapter, verse and text fields.');
      const skipped = (rowCount ?? data.length) - verses.length;
      if (installed[abbrev] && !window.confirm('Replace the installed ' + abbrev + ' translation with this file?')) {
        show(status, 'info', 'Import cancelled. The installed translation is unchanged.');
        return;
      }
      const result = await waitFor(api.importTranslation({ abbrev, data: verses }),
        'No reply from AnchorCast. Check Installed Translations before trying again.');
      if (!result?.success && !result?.ok) throw new Error(result?.error || 'Import failed.');
      if (!selectedCode && code.value.trim() === customCode) code.value = '';

      const count = result.verseCount ?? result.count ?? verses.length;
      const suffix = skipped ? ' Skipped ' + skipped.toLocaleString() + (skipped === 1 ? ' unusable row.' : ' unusable rows.') : '';
      const summary = abbrev + ' saved (' + count.toLocaleString() + (count === 1 ? ' verse).' : ' verses).');
      show(status, 'ok', '✓ ' + summary + suffix);
      // Saving and refreshing are separate operations. Never report a failed
      // write if the save succeeded but the installed list could not refresh.
      try {
        const versions = await waitFor(loadBvmGrid(), 'Refresh timed out.');
        if (!versions?.[abbrev]) throw new Error('Translation missing from list.');
      } catch {
        show(status, 'info', summary + suffix + ' Reopen Bible Manager to verify the installed list.');
      }
    } catch (error) {
      show(status, 'err', '⚠ ' + (error?.message || 'Import failed.'));
    } finally {
      busy = input.disabled = customButton.disabled = false;
      zone.removeAttribute('aria-disabled');
    }
  }

  // A card's abbreviation belongs to that one file picker only. Don't leave
  // it in the custom field, where the next upload could overwrite that Bible.
  window.promptUpload = (id = '') => {
    if (busy) return;
    pickerCode = id;
    input.click();
  };
  input.addEventListener('cancel', () => { pickerCode = ''; });
  input.addEventListener('change', () => {
    const file = input.files[0];
    const id = pickerCode;
    pickerCode = '';
    input.value = ''; // Allow retrying the exact same file after an error.
    if (file) return runImport(file, id);
  });
  zone.addEventListener('click', () => window.promptUpload());
  zone.addEventListener('keydown', event => {
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault();
      window.promptUpload();
    }
  });
  zone.addEventListener('dragover', event => {
    event.preventDefault();
    if (!busy) zone.classList.add('over');
  });
  zone.addEventListener('dragleave', () => zone.classList.remove('over'));
  zone.addEventListener('drop', event => {
    event.preventDefault();
    zone.classList.remove('over');
    const file = event.dataTransfer.files[0];
    if (file) return runImport(file);
  });
  customButton.addEventListener('click', () => runImport(null));
})();
