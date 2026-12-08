/**
 * fileSources.js  ("My Files")
 * ──────────────────────────────────────────────────────────────
 * Remembers where the user's files and folders are (File System
 * Access API, Chrome / Edge desktop) and loads them into every tab
 * with one "Load My Files" click.
 *
 *  • Each source is a file or folder handle saved in IndexedDB
 *    (`tfc-sources` / `sources`, this browser on this computer).
 *    Nothing is uploaded anywhere.
 *  • Loading re-reads the current version from disk and puts it into
 *    each tab's own <input type="file"> — the same way a drop does
 *    (DataTransfer + change event) — so every tab loads it with its
 *    existing code. The change event carries `detail.replace = true`
 *    so multi-file tabs drop their old list first (FileHandler passes
 *    it on as `opts.replace`).
 *  • A wrong file (no expected sheet) is never saved and never handed
 *    to the tabs — only the sheet names are read to check it.
 */

const FileSources = (() => {
    'use strict';

    const SUPPORTED = typeof window.showOpenFilePicker === 'function' &&
                      typeof window.showDirectoryPicker === 'function';
    const $ = id => document.getElementById(id);

    const EXCEL_RE = /\.(xlsx|xlsm|xls|xlsb|csv)$/i;

    // A sheet requirement: exact name, or "name contains" (case-insensitive)
    const exact    = name => ({ label: `"${name}"`, test: n => n === name.toLowerCase() });
    const contains = part => ({ label: `a sheet with "${part}" in its name`, test: n => n.includes(part.toLowerCase()) });

    // Sources and the inputs each one fills
    const SOURCES = [
        { id: 'rftxMaster', kind: 'file', label: 'RF-TX Master Tracking',
          hint: 'Total Task Tracking New 2026.xlsm', sheets: [exact('Invoicing Track')],
          usedBy: 'RF-TX Tracking Update',
          inputs: ['masterInput'] },
        { id: 'rftxCoord', kind: 'dir', label: 'RF-TX Coordinator Sheets folder',
          hint: 'the folder holding the coordinator Excel files',
          usedBy: 'RF-TX Tracking Update — every Excel file in the folder',
          inputs: ['coordinatorInput'] },
        { id: 'pocMaster', kind: 'file', label: 'POC Master Tracking',
          hint: 'POC3 Tracking workbook', sheets: [exact('POC3 Tracking')],
          usedBy: 'POC Tracking Update',
          inputs: ['pocMasterInput'] },
        { id: 'pocCoord', kind: 'dir', label: 'POC Coordinator Sheets folder',
          hint: 'the folder holding the POC coordinator Excel files',
          usedBy: 'POC Tracking Update — every Excel file in the folder',
          inputs: ['pocCoordinatorInput'] },
        { id: 'siteIdFiles', kind: 'dir', label: 'Site ID-JC source folder',
          hint: 'the folder holding the files you drop into the Site ID-JC tab',
          usedBy: 'Site ID-JC File — every Excel file in the folder (each needs an "Invoicing Track" or "POC3 Tracking" sheet)',
          inputs: ['siteIdInput'] },
        { id: 'siteIdJc', kind: 'file', label: 'Site ID-JC File',
          hint: 'Dropbox › VF Project › Tracking › SiteID_JC_New.xlsx', sheets: [contains('Tracking')],
          usedBy: 'Allowance Checker (runs the analysis for the selected month)',
          inputs: ['allowanceMasterInput'] },
    ];

    // Tabs are filled in this order (Allowance last — it fetches the Google Sheets)
    const INPUT_ORDER = ['masterInput', 'coordinatorInput', 'pocMasterInput',
                         'pocCoordinatorInput', 'siteIdInput', 'allowanceMasterInput'];

    /* ── Wrong-file guard ─────────────────────────────────────── */
    async function sheetCheck(file, need) {
        if (!need || !need.length || !window.XLSX) return { missing: [], names: [] };
        let names = [];
        try {
            const buf = await file.arrayBuffer();
            names = XLSX.read(buf, { type: 'array', bookSheets: true }).SheetNames || [];
        } catch (_) { names = []; }
        const have = names.map(n => n.trim().toLowerCase());
        return { missing: need.filter(r => !have.some(r.test)), names };
    }
    function wrongFileText(file, chk) {
        return `Wrong file: "${file.name}" has no ${chk.missing.map(m => m.label).join(' / ')} sheet` +
            (chk.names.length ? ` (it has: ${chk.names.slice(0, 6).join(', ')}${chk.names.length > 6 ? '…' : ''})` : '') +
            '. Click Change and pick the right file.';
    }

    /* ── IndexedDB (handles are structured-cloneable) ─────────── */
    const DB_NAME = 'tfc-sources', STORE = 'sources';
    function db() {
        return new Promise((res, rej) => {
            const r = indexedDB.open(DB_NAME, 1);
            r.onupgradeneeded = () => r.result.createObjectStore(STORE);
            r.onsuccess = () => res(r.result);
            r.onerror   = () => rej(r.error);
        });
    }
    async function idb(mode, fn) {
        const d = await db();
        return new Promise((res, rej) => {
            const tx  = d.transaction(STORE, mode);
            const req = fn(tx.objectStore(STORE));
            tx.oncomplete = () => res(req && req.result);
            tx.onerror    = () => rej(tx.error);
        });
    }
    const idbGet = k => idb('readonly', s => s.get(k));
    const idbSet = (k, v) => idb('readwrite', s => s.put(v, k));
    const idbDel = k => idb('readwrite', s => s.delete(k));

    /* ── State + permissions ──────────────────────────────────── */
    const state = {};            // id → { handle, status, note }

    // In the installed app window Chrome can leave requestPermission()
    // pending with no visible prompt, which froze Load My Files for good.
    // Give up after a while; picking the file again (Change) grants access.
    const PERMISSION_TIMEOUT_MS = 15000;
    async function ensurePermission(handle) {
        const opts = { mode: 'read' };
        try {
            if ((await handle.queryPermission(opts)) === 'granted') return 'granted';
            const ask = handle.requestPermission(opts).then(r => r === 'granted' ? 'granted' : 'denied');
            const timeout = new Promise(r => setTimeout(() => r('timeout'), PERMISSION_TIMEOUT_MS));
            return await Promise.race([ask, timeout]);
        } catch (e) {
            return e && e.name === 'SecurityError' ? 'needs-click' : 'error';
        }
    }

    async function loadSaved() {
        for (const s of SOURCES) {
            const handle = await idbGet('h:' + s.id).catch(() => null);
            state[s.id] = { handle: handle || null, status: handle ? 'saved' : 'unset', note: '' };
        }
    }

    /* ── Folder reading: Excel files directly in the folder ───── */
    async function folderExcelFiles(dir) {
        const files = [];
        for await (const entry of dir.values()) {
            if (entry.kind !== 'file') continue;
            if (entry.name.startsWith('~$') || entry.name.startsWith('.')) continue;
            if (!EXCEL_RE.test(entry.name)) continue;
            files.push(await entry.getFile());
        }
        files.sort((a, b) => a.name.localeCompare(b.name));
        return files;
    }

    /* ── Filling the tabs' inputs ─────────────────────────────── */
    function setInputFiles(id, files) {
        const input = $(id);
        if (!input || !files.length) return false;
        const dt = new DataTransfer();
        files.forEach(f => dt.items.add(f));
        input.files = dt.files;
        input.dispatchEvent(new CustomEvent('change', { bubbles: true, detail: { replace: true } }));
        return true;
    }
    const pause = ms => new Promise(r => setTimeout(r, ms));

    /* ── Load everything ──────────────────────────────────────── */
    let _busy = false;
    async function loadAll() {
        if (!SUPPORTED) { showTab(); return; }
        if (_busy) return;
        const set = SOURCES.filter(s => state[s.id] && state[s.id].handle);
        if (!set.length) { showTab(); setStatus('Set your files first — pick each one once below.'); return; }
        _busy = true;
        setBusy(true);
        try {
            // 1. permissions (Chrome asks once per source per session)
            const blocked = [];
            let timedOut = false;
            for (const s of set) {
                if (timedOut) {          // don't wait 15 s per source once Chrome has stopped answering
                    const p = await state[s.id].handle.queryPermission({ mode: 'read' }).catch(() => 'prompt');
                    if (p === 'granted') { state[s.id].status = 'saved'; state[s.id].note = ''; continue; }
                    state[s.id].status = 'blocked';
                    state[s.id].note = 'Chrome did not ask for access — click Change and pick it again';
                    blocked.push(s.label);
                    continue;
                }
                setStatus(`Waiting for Chrome's OK to read "${state[s.id].handle.name}" — choose Allow in the prompt…`);
                const p = await ensurePermission(state[s.id].handle);
                if (p === 'timeout') timedOut = true;
                state[s.id].status = p === 'granted' ? 'saved' : 'blocked';
                state[s.id].note   = p === 'granted' ? '' :
                    p === 'needs-click' ? 'click Load My Files again to allow' :
                    p === 'timeout'     ? 'Chrome did not ask for access — click Change and pick it again' :
                                          'access not allowed';
                if (p !== 'granted') blocked.push(s.label);
            }
            render();
            if (blocked.length === set.length) {
                setStatus(timedOut
                    ? 'Chrome did not show its permission prompt. Click Change on each row and pick the same file / folder again — that gives access for this session — then click Load My Files.'
                    : `Chrome needs your OK to read: ${blocked.join(', ')}. Click Load My Files again and choose Allow.`);
                return;
            }

            // 2. read every source from disk, collect the files per input
            const fills = new Map();     // inputId → File[]
            const add = (id, files) => fills.set(id, (fills.get(id) || []).concat(files));
            let done = 0;
            for (const s of set) {
                const st = state[s.id];
                if (st.status !== 'saved') continue;
                try {
                    if (s.kind === 'file') {
                        setStatus(`Reading ${st.handle.name}…`);
                        const file = await st.handle.getFile();
                        const chk  = await sheetCheck(file, s.sheets);
                        if (chk.missing.length) {
                            st.status = 'error'; st.note = wrongFileText(file, chk); render(); continue;
                        }
                        s.inputs.forEach(id => add(id, [file]));
                        st.note = `file saved ${fmtTime(file.lastModified)}`;
                    } else {
                        setStatus(`Reading folder ${st.handle.name}…`);
                        const files = await folderExcelFiles(st.handle);
                        if (!files.length) {
                            st.status = 'error'; st.note = 'no Excel files in this folder'; render(); continue;
                        }
                        s.inputs.forEach(id => add(id, files));
                        st.note = `${files.length} file${files.length > 1 ? 's' : ''}: ` +
                                  files.map(f => f.name).join(', ');
                    }
                    st.status = 'loaded';
                    done++;
                } catch (e) {
                    st.status = 'error';
                    st.note = e && e.name === 'NotFoundError' ? 'not found — moved or renamed? Set it again'
                            : e && e.name === 'NotReadableError' ? 'file is locked or still syncing — try again in a moment'
                            : (e && e.message) || String(e);
                }
                render();
            }

            // 3. hand them to the tabs (one change event per input)
            setStatus('Loading into the tabs…');
            for (const id of INPUT_ORDER) {
                if (fills.has(id)) { setInputFiles(id, fills.get(id)); await pause(40); }
            }

            const when = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
            setStatus(`Loaded ${done} of ${set.length} at ${when}` +
                      (blocked.length ? ` — still needs your OK: ${blocked.join(', ')}` : '') + '.');
            $('loadSourcesNote').textContent = 'Loaded ' + when;
        } finally {
            _busy = false;
            setBusy(false);
            render();
        }
    }

    /* ── Picking / clearing sources ───────────────────────────── */
    async function pick(id) {
        const s = SOURCES.find(x => x.id === id);
        try {
            let handle;
            if (s.kind === 'file') {
                [handle] = await window.showOpenFilePicker({
                    id: 'tfc-' + id, multiple: false,
                    types: [{ description: 'Excel', accept: { 'application/octet-stream': ['.xlsm', '.xlsx', '.xls', '.xlsb'] } }],
                });
            } else {
                handle = await window.showDirectoryPicker({ id: 'tfc-' + id, mode: 'read' });
            }
            if (s.kind === 'file' && s.sheets) {
                setStatus(`Checking ${handle.name}…`);
                const file = await handle.getFile();
                const chk  = await sheetCheck(file, s.sheets);
                if (chk.missing.length) {
                    const msg = wrongFileText(file, chk).replace('Click Change and pick the right file.', `Not saved — pick ${s.hint}.`);
                    if (state[id]) state[id].note = msg;
                    setStatus(`✖ ${s.label}: ${msg}`);
                    render();
                    return;
                }
            }
            await idbSet('h:' + id, handle);
            state[id] = { handle, status: 'saved', note: 'set — click Load My Files to read it' };
            setStatus(`✔ ${s.label} set to ${handle.name}.`);
            render();
        } catch (e) {
            if (e && e.name !== 'AbortError') setStatus(`Could not set ${s.label}: ${e.message}`);
        }
    }
    async function clear(id) {
        await idbDel('h:' + id);
        state[id] = { handle: null, status: 'unset', note: '' };
        render();
    }

    /* ── UI ───────────────────────────────────────────────────── */
    function fmtTime(ms) {
        const d = new Date(ms);
        return d.toLocaleDateString([], { day: '2-digit', month: 'short' }) + ' ' +
               d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    }
    function setStatus(t) { const e = $('srcStatus'); if (e) e.textContent = t; }
    function setBusy(b) {
        [$('loadSourcesBtn'), $('srcLoadBtn')].forEach(x => {
            if (x) { x.disabled = b; x.classList.toggle('is-busy', b); }
        });
    }
    function showTab() { const btn = $('tabBtnSources'); if (btn) btn.click(); }
    const esc = s => String(s == null ? '' : s)
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

    const BADGE = {
        unset:   ['Not set',  'src-badge--off'],
        saved:   ['Saved',    'src-badge--saved'],
        loaded:  ['Loaded',   'src-badge--ok'],
        blocked: ['Needs OK', 'src-badge--warn'],
        error:   ['Problem',  'src-badge--bad'],
    };
    function render() {
        const tb = $('srcRows');
        if (!tb) return;
        tb.innerHTML = SOURCES.map(s => {
            const st = state[s.id] || { status: 'unset' };
            const [txt, cls] = BADGE[st.status] || BADGE.unset;
            const where = st.handle
                ? (s.kind === 'dir' ? '📁 ' : '📄 ') + esc(st.handle.name)
                : `<span class="src-sub">${esc(s.hint)}</span>`;
            return `<tr>
                <td><strong>${esc(s.label)}</strong><div class="src-sub">${esc(s.usedBy)}</div></td>
                <td>${where}${st.note ? `<div class="src-note">${esc(st.note)}</div>` : ''}</td>
                <td><span class="src-badge ${cls}">${txt}</span></td>
                <td class="src-actions">
                    <button class="btn btn-outline src-pick" data-id="${s.id}" type="button">${st.handle ? 'Change' : 'Set'}</button>
                    ${st.handle ? `<button class="btn btn-outline src-clear" data-id="${s.id}" type="button">Clear</button>` : ''}
                </td>
            </tr>`;
        }).join('');
        tb.querySelectorAll('.src-pick').forEach(b => b.addEventListener('click', () => pick(b.dataset.id)));
        tb.querySelectorAll('.src-clear').forEach(b => b.addEventListener('click', () => clear(b.dataset.id)));
    }

    function init() {
        if (!$('panelSources')) return;
        if (!SUPPORTED) {
            $('srcUnsupported').hidden = false;
            $('srcMain').hidden = true;
            const sb = $('loadSourcesBtn');
            if (sb) { sb.title = 'Remembering files needs Chrome or Edge on a computer'; sb.addEventListener('click', showTab); }
            return;
        }
        $('loadSourcesBtn').addEventListener('click', loadAll);
        $('srcLoadBtn').addEventListener('click', loadAll);
        loadSaved().then(render).catch(e => setStatus('Saved files could not be read: ' + e.message));
    }

    // test hook (headless tests set handles without the picker)
    window.TFCSources = {
        async setHandle(id, handle) { await idbSet('h:' + id, handle); state[id] = { handle, status: 'saved', note: '' }; render(); },
        loadAll,
        get state() { return state; },
    };

    return { init, loadAll };

})();
