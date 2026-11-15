/**
 * siteIdJc.js
 * ──────────────────────────────────────────────────────────────
 * Self-contained module for the "Site ID-JC File" tab.
 *
 * Accepts multiple tracking files (PC Tracking and/or POC Tracking).
 * For each file it locates the relevant sheet tab and extracts rows,
 * then combines everything into a single 4-column output:
 *
 *   A  Site ID-JC   – Site ID + "-" + Job Code  (e.g. "D1234-MK001")
 *   B  Task Date    – date value from the sheet
 *   C  Old/New      – date < 2026-01-01 → "Old", else → "New"
 *   D  Contractor   – contractor / installation team
 *   E  Conflict     – "Conflict" when the same combo is both Old and New
 *
 * Sheet detection:
 *   Any sheet whose name contains "Tracking" (case-insensitive).
 *   If more than one such sheet exists in a file, an error is shown.
 *
 * Output cleanup (always applied):
 *   - De-duplication: the same Site ID-JC combination repeats many times
 *     across the source files; only one row per combination survives.
 *   - Old/New conflict check: if the same combination is classified once
 *     as "Old" and once as "New", BOTH rows are kept (one per class),
 *     highlighted red in the workbook and listed in the conflicts panel.
 *
 * Column name variants handled automatically:
 *   Site ID      : "Physical Site ID" (PC) | "Site ID" (POC)
 *   Job Code     : "Job Code" (both)
 *   Task Date    : "Task Date" (PC) | "Installation Date" (POC)
 *   Contractor   : "Contractor" (PC) | "Installation Team" (POC)
 *
 * Dependencies: FileHandler (fileHandler.js), XLSX (SheetJS CDN)
 */

const SiteIdJc = (() => {
    'use strict';

    /* ── Configuration ────────────────────────────────────────── */
    const OLD_CUTOFF  = '2026-01-01';
    const JC_DUPE_SKIP_PREFIXES = ['mk', 'mw', 'wl', 'fd', 'ag', 'az', 'td', 'old', 'na'];

    /* ── Column detection rules ───────────────────────────────── */
    // Listed most-specific first so exact match on the longer term wins.
    const COL_RULES = [
        // PC: "Physical Site ID"  |  POC: "Site ID"
        { key: 'siteId',     terms: ['physical site id', 'physical site_id', 'site id', 'site_id', 'siteid'] },
        // Both: "Job Code"
        { key: 'jobCode',    terms: ['job code', 'job_code', 'jobcode', 'jc#', 'jc'] },
        // PC: "Task Date"  |  POC: "Installation Date"
        { key: 'taskDate',   terms: ['installation date', 'task date', 'task_date', 'install date'] },
        // PC: "Contractor"  |  POC: "Installation Team"
        { key: 'contractor', terms: ['installation team', 'contractor', 'sub-contractor', 'subcontractor'] },
    ];

    /* ── Module-private state ─────────────────────────────────── */
    let _files    = [];     // File[] — currently loaded files
    let _workbook = null;   // held for the download button

    /* ── Helpers ──────────────────────────────────────────────── */
    const $       = id => document.getElementById(id);
    const escHtml = s  => String(s)
        .replace(/&/g, '&amp;').replace(/</g, '&lt;')
        .replace(/>/g, '&gt;').replace(/"/g, '&quot;');

    /* ── Fuzzy column finder ──────────────────────────────────── */
    function detectColumns(headers) {
        const result = {};
        // Collapse all whitespace variants (including non-breaking spaces
        // that Excel embeds silently) into a regular space before comparing.
        const lower = headers.map(h =>
            (h || '').toString().replace(/\s+/g, ' ').toLowerCase().trim()
        );

        for (const { key, terms } of COL_RULES) {
            // Pass 1: exact match (header equals one of the terms exactly)
            let idx = lower.findIndex(h => terms.includes(h));
            // Pass 2: contains match
            if (idx === -1) {
                idx = lower.findIndex(h => terms.some(t => h.includes(t)));
            }
            // Pass 3: adjacent-pair match for two-level merged headers.
            // Files with group headers (e.g. "Installation" merged over
            // "Date" and "Team" sub-columns) produce separate entries in
            // sheet.headers like ['Installation', 'Date', 'Installation', 'Team'].
            // Concatenating adjacent pairs recovers 'installation date' /
            // 'installation team' so the normal term list can match them.
            if (idx === -1) {
                for (let j = 0; j < lower.length - 1; j++) {
                    const pair = lower[j] + ' ' + lower[j + 1];
                    if (terms.some(t => pair === t)) {
                        idx = j + 1;  // use the sub-column (Date/Team), not the group (Installation)
                        break;
                    }
                }
            }
            result[key] = idx;
        }
        return result;   // { siteId: N, jobCode: N, taskDate: N, contractor: N }
    }

    /* ── Sheet finder ─────────────────────────────────────────── */
    /**
     * Search the parsed sheets array for any sheet whose name contains "tracking".
     * - Exactly 1 match → use it.
     * - More than 1 match → return an error listing the ambiguous names.
     * - No match → return { sheet: null }.
     *
     * Returns { sheet, sheetType, error } where error is a string or null.
     */
    function findTargetSheet(sheets) {
        const matches = sheets.filter(s =>
            s.name.toLowerCase().includes('tracking')
        );

        if (matches.length === 1) {
            return { sheet: matches[0], sheetType: matches[0].name, error: null };
        }

        if (matches.length > 1) {
            const names = matches.map(s => `"${s.name}"`).join(', ');
            return {
                sheet: null,
                sheetType: null,
                error: `Multiple sheets containing "Tracking" found: ${names}. ` +
                       `Please keep only the relevant sheet or rename the others.`,
            };
        }

        return { sheet: null, sheetType: null, error: null };
    }

    /* ── Date parser ──────────────────────────────────────────── */
    const MONTH_MAP = {
        jan:0, feb:1, mar:2, apr:3, may:4, jun:5,
        jul:6, aug:7, sep:8, oct:9, nov:10, dec:11
    };

    function parseDate(dateStr) {
        const s = (dateStr || '').toString().trim();
        if (!s) return null;

        // ISO: yyyy-mm-dd
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return new Date(s);

        // dd-Mon-yy or dd-Mon-yyyy  (e.g. 29-Apr-25 / 29-Apr-2025)
        const dmy = s.match(/^(\d{1,2})-([A-Za-z]{3})-(\d{2,4})$/);
        if (dmy) {
            const day   = parseInt(dmy[1], 10);
            const month = MONTH_MAP[dmy[2].toLowerCase()];
            let   year  = parseInt(dmy[3], 10);
            if (year < 100) year += 2000;
            if (month === undefined) return null;
            return new Date(year, month, day);
        }

        // dd/mm/yyyy or mm/dd/yyyy
        const slash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
        if (slash) {
            const a = parseInt(slash[1], 10);
            const b = parseInt(slash[2], 10);
            const y = parseInt(slash[3], 10);
            if (a > 12) return new Date(y, b - 1, a);
            return new Date(y, a - 1, b);
        }

        const d = new Date(s);
        return isNaN(d.getTime()) ? null : d;
    }

    /* ── Date formatter ──────────────────────────────────────── */
    const MONTH_NAMES = ['Jan','Feb','Mar','Apr','May','Jun',
                         'Jul','Aug','Sep','Oct','Nov','Dec'];

    function formatDate(dateStr) {
        const d = parseDate(dateStr);
        if (!d) return dateStr;
        const dd   = String(d.getDate()).padStart(2, '0');
        const mmm  = MONTH_NAMES[d.getMonth()];
        const yyyy = d.getFullYear();
        return `${dd}-${mmm}-${yyyy}`;
    }

    /* ── Date classifier ──────────────────────────────────────── */
    // Use local-time constructor to avoid UTC-offset shifting the cutoff date.
    const CUTOFF = new Date(2026, 0, 1);

    function classifyDate(dateStr) {
        const d = parseDate(dateStr);
        if (!d) return '';
        return d < CUTOFF ? 'Old' : 'New';
    }

    /* ── Cell styles ──────────────────────────────────────────── */
    const HEADER_STYLE = {
        fill: { fgColor: { rgb: '0070C0' } },
        font: { color: { rgb: 'FFFFFF' }, bold: true },
        border: {
            top:    { style: 'thin', color: { rgb: '000000' } },
            bottom: { style: 'thin', color: { rgb: '000000' } },
            left:   { style: 'thin', color: { rgb: '000000' } },
            right:  { style: 'thin', color: { rgb: '000000' } },
        },
    };

    const DATA_STYLE = {
        border: {
            top:    { style: 'thin', color: { rgb: '000000' } },
            bottom: { style: 'thin', color: { rgb: '000000' } },
            left:   { style: 'thin', color: { rgb: '000000' } },
            right:  { style: 'thin', color: { rgb: '000000' } },
        },
    };

    // Rows whose Site ID-JC combo is classified both Old and New
    const CONFLICT_STYLE = {
        fill: { fgColor: { rgb: 'FFC7CE' } },
        font: { color: { rgb: '9C0006' }, bold: true },
        border: {
            top:    { style: 'thin', color: { rgb: '000000' } },
            bottom: { style: 'thin', color: { rgb: '000000' } },
            left:   { style: 'thin', color: { rgb: '000000' } },
            right:  { style: 'thin', color: { rgb: '000000' } },
        },
    };

    /* ── De-duplication + Old/New conflict detection ──────────── */
    /**
     * Collapses repeated Site ID-JC combinations into a single row.
     * A combination that carries more than one Old/New classification is
     * a conflict: one row per class is kept so both stay visible.
     *
     * @param  {Array<{combo,date,oldNew,contractor,file}>} entries
     * @return {{ dataRows, conflictRows:Set<number>, conflicts:Array, duplicatesRemoved:number }}
     */
    function dedupeAndCheckConflicts(entries) {
        // Map<comboLower, { combo, variants: Map<oldNew, {entry, count, files:Set, dates:Set}> }>
        const byCombo = new Map();

        // Old first, then New, then anything else — keeps the two sides of a
        // conflict adjacent and in a predictable order.
        const CLASS_ORDER = { 'Old': 0, 'New': 1 };
        const byClass = (a, b) =>
            (CLASS_ORDER[a] ?? 2) - (CLASS_ORDER[b] ?? 2);

        entries.forEach((e, i) => {
            // Rows with no Site ID and no Job Code carry nothing to match on —
            // give each its own key so they are never merged together.
            const combo = e.combo.trim();
            const key   = combo ? combo.toLowerCase() : ` ${i}`;
            if (!byCombo.has(key)) byCombo.set(key, { combo: e.combo, variants: new Map() });
            const rec  = byCombo.get(key);
            const vKey = e.oldNew || '';
            if (!rec.variants.has(vKey)) {
                rec.variants.set(vKey, { entry: e, count: 0, files: new Set(), dates: new Set() });
            }
            const v = rec.variants.get(vKey);
            v.count++;
            v.files.add(e.file);
            if (e.date) v.dates.add(e.date);
        });

        const dataRows      = [];
        const conflictRows  = new Set();   // 0-based index into dataRows
        const conflicts     = [];

        byCombo.forEach(rec => {
            // Rows with an unparseable date ('' class) are dropped when the
            // same combo also has a properly classified row.
            const classes = [...rec.variants.keys()].filter(k => k !== '').sort(byClass);
            const keep    = classes.length > 0 ? classes : [...rec.variants.keys()];
            const isConflict = classes.length > 1;

            if (isConflict) {
                conflicts.push({
                    combo:    rec.combo,
                    variants: keep.map(k => ({
                        label: k,
                        count: rec.variants.get(k).count,
                        dates: [...rec.variants.get(k).dates],
                        files: [...rec.variants.get(k).files],
                    })),
                });
            }

            keep.forEach(k => {
                const e = rec.variants.get(k).entry;
                if (isConflict) conflictRows.add(dataRows.length);
                dataRows.push([
                    e.combo, e.date, e.oldNew, e.contractor,
                    isConflict ? 'Conflict' : '',
                ]);
            });
        });

        return {
            dataRows,
            conflictRows,
            conflicts,
            duplicatesRemoved: entries.length - dataRows.length,
        };
    }

    /* ── Excel workbook builder ───────────────────────────────── */
    function buildWorkbook(dataRows, conflictRows = new Set()) {
        const headers = ['Site ID-JC', 'Task Date', 'Old/New', 'Contractor', 'Conflict'];
        const ws      = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);

        const widths = headers.map(h => h.length);
        dataRows.forEach(row => {
            row.forEach((cell, i) => {
                if (cell != null) {
                    widths[i] = Math.min(Math.max(widths[i], String(cell).length), 60);
                }
            });
        });
        ws['!cols'] = widths.map(w => ({ wch: w + 2 }));

        // Apply header colour and border styles
        for (let c = 0; c < headers.length; c++) {
            const ref = XLSX.utils.encode_cell({ r: 0, c });
            if (ws[ref]) ws[ref].s = HEADER_STYLE;
        }
        for (let r = 1; r <= dataRows.length; r++) {
            const style = conflictRows.has(r - 1) ? CONFLICT_STYLE : DATA_STYLE;
            for (let c = 0; c < headers.length; c++) {
                const ref = XLSX.utils.encode_cell({ r, c });
                if (ws[ref]) ws[ref].s = style;
            }
        }

        ws['!freeze'] = { xSplit: 0, ySplit: 1 };

        // Header autofilter so the Conflict column can be filtered on open
        ws['!autofilter'] = {
            ref: XLSX.utils.encode_range(
                { r: 0, c: 0 },
                { r: dataRows.length, c: headers.length - 1 }
            ),
        };

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Tracking');
        return wb;
    }

    /* ── Progress helpers ─────────────────────────────────────── */
    function setProgress(pct, text) {
        $('siteIdProgressBar').style.width  = pct + '%';
        $('siteIdProgressText').textContent = text;
    }
    function showProgress() { $('siteIdProgressSection').hidden = false; setProgress(0, 'Starting…'); }
    function hideProgress() { $('siteIdProgressSection').hidden = true; }

    function flashCardBar() {
        const prog = $('siteIdProgress');
        const bar  = $('siteIdBar');
        prog.hidden     = false;
        bar.style.width = '0%';
        requestAnimationFrame(() => requestAnimationFrame(() => {
            bar.style.width = '100%';
        }));
        setTimeout(() => { bar.style.width = '0%'; prog.hidden = true; }, 800);
    }

    /* ── File list renderer ───────────────────────────────────── */
    function renderFiles() {
        const fileList = $('siteIdFileList');
        const dropZone = $('siteIdDropZone');

        if (_files.length === 0) {
            fileList.innerHTML = '<p class="no-files">No files uploaded yet</p>';
            dropZone.classList.remove('has-files');
            return;
        }

        dropZone.classList.add('has-files');
        fileList.innerHTML = _files.map((f, i) => `
            <div class="file-item">
                <div class="file-item-name">
                    <span>📄</span>
                    <span class="fname" title="${escHtml(f.name)}">${escHtml(f.name)}</span>
                    <span class="file-status">✓</span>
                </div>
                <button class="file-remove" data-index="${i}" title="Remove this file">✕</button>
            </div>
        `).join('');

        fileList.querySelectorAll('.file-remove').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const idx = parseInt(e.currentTarget.dataset.index, 10);
                _files.splice(idx, 1);
                renderFiles();
                if (_files.length === 0) {
                    $('siteIdResultsSection').hidden = true;
                    hideProgress();
                    _workbook = null;
                } else {
                    processAll();
                }
            });
        });
    }

    /* ── Duplicate JC panel renderer ─────────────────────────── */
    function renderDuplicateJcPanel(dupes) {
        const panel = $('siteIdDuplicateJcPanel');
        if (dupes.length === 0) { panel.hidden = true; return; }

        $('siteIdDuplicateJcTitle').textContent =
            `🔴 ${dupes.length} Job Code${dupes.length > 1 ? 's' : ''} linked to multiple sites`;

        $('siteIdDuplicateJcList').innerHTML = dupes.map(({ jc, sites }) => {
            const siteTags = [...sites.entries()].map(([siteId, files]) => {
                const fileList = [...files].map(f =>
                    `<span style="color:var(--gray-400);font-size:.74rem;">(${escHtml(f)})</span>`
                ).join(' ');
                return `<span class="jc-site-item">${escHtml(siteId)} ${fileList}</span>`;
            }).join('');
            return `<li>
                <span class="jc-tag">${escHtml(jc)}</span>
                <span class="jc-sites">${siteTags}</span>
            </li>`;
        }).join('');

        panel.hidden = false;
    }

    /* ── Old/New conflict panel renderer ─────────────────────── */
    function renderOldNewPanel(conflicts) {
        const panel = $('siteIdOldNewPanel');
        if (conflicts.length === 0) { panel.hidden = true; return; }

        $('siteIdOldNewTitle').textContent =
            `🔴 ${conflicts.length} Site ID-JC combination${conflicts.length > 1 ? 's' : ''} ` +
            `classified both Old and New`;

        $('siteIdOldNewList').innerHTML = conflicts.map(({ combo, variants }) => {
            const tags = variants.map(v => {
                // A class can span many dates — show the first few only.
                const shown = v.dates.slice(0, 3).map(d => escHtml(d)).join(', ');
                const more  = v.dates.length > 3 ? ` +${v.dates.length - 3}` : '';
                const dates = v.dates.length ? ` — ${shown}${more}` : '';
                const files = v.files.map(f =>
                    `<span style="color:var(--gray-400);font-size:.74rem;">(${escHtml(f)})</span>`
                ).join(' ');
                return `<span class="jc-site-item"><b>${escHtml(v.label)}</b>${dates} ` +
                       `<span style="color:var(--gray-500);">×${v.count}</span> ${files}</span>`;
            }).join('');
            return `<li>
                <span class="jc-tag">${escHtml(combo)}</span>
                <span class="jc-sites">${tags}</span>
            </li>`;
        }).join('');

        panel.hidden = false;
    }

    /* ── Main processing function ─────────────────────────────── */
    async function processAll() {
        if (_files.length === 0) return;

        $('siteIdResultsSection').hidden = true;
        _workbook = null;
        showProgress();

        const allRows    = [];
        const skipped    = [];
        // Map<jcLower, { jc: string, sites: Map<siteId, Set<fileName>> }>
        const jcTracker  = new Map();

        try {
            for (let i = 0; i < _files.length; i++) {
                const file = _files[i];
                const pct  = Math.round(10 + 80 * i / _files.length);
                setProgress(pct, `Reading ${file.name}… (${i + 1} / ${_files.length})`);

                try {
                    // Use "job code" as the hint — present in both file types
                    const sheets = await FileHandler.readFile(file, undefined, 'job code');
                    const { sheet, sheetType, error } = findTargetSheet(sheets);

                    if (error) {
                        skipped.push(`"${file.name}" — ${error}`);
                        continue;
                    }

                    if (!sheet) {
                        const names = sheets.map(s => `"${s.name}"`).join(', ');
                        skipped.push(`"${file.name}" — no sheet containing "Tracking" found (available: ${names})`);
                        continue;
                    }

                    if (!sheet.headers || sheet.headers.length === 0) {
                        skipped.push(`"${file.name}" — sheet "${sheetType}" is empty`);
                        continue;
                    }

                    const cols = detectColumns(sheet.headers);

                    // Validate required columns
                    const missing = Object.entries(cols)
                        .filter(([, idx]) => idx === -1)
                        .map(([key]) => key);

                    if (missing.length > 0) {
                        skipped.push(
                            `"${file.name}" (${sheetType}) — could not find columns: ${missing.join(', ')}. ` +
                            `Headers: ${sheet.headers.filter(Boolean).join(' | ')}`
                        );
                        continue;
                    }

                    const rows = sheet.rows
                        .map(row => {
                            const siteId     = String(row[cols.siteId]     || '').trim();
                            const jobCode    = String(row[cols.jobCode]    || '').trim();
                            const taskDate   = String(row[cols.taskDate]   || '').trim();
                            const contractor = String(row[cols.contractor] || '').trim();

                            // Track JC → site mappings for duplicate detection.
                            // Skip rows from any file whose name contains "old" (case-insensitive)
                            // — these are historical files and their JCs should never trigger conflicts.
                            if (siteId && jobCode &&
                                !JC_DUPE_SKIP_PREFIXES.some(p => jobCode.toLowerCase().startsWith(p)) &&
                                !/old/i.test(file.name)) {
                                const jcLower = jobCode.toLowerCase();
                                if (!jcTracker.has(jcLower)) {
                                    jcTracker.set(jcLower, { jc: jobCode, sites: new Map() });
                                }
                                const entry = jcTracker.get(jcLower);
                                if (!entry.sites.has(siteId)) {
                                    entry.sites.set(siteId, new Set());
                                }
                                entry.sites.get(siteId).add(file.name);
                            }

                            const siteIdJc = (siteId && jobCode)
                                ? `${siteId}-${jobCode}`
                                : (siteId || jobCode);

                            return {
                                combo:      siteIdJc,
                                date:       formatDate(taskDate),
                                oldNew:     classifyDate(taskDate),
                                contractor,
                                file:       file.name,
                            };
                        })
                        .filter(r => r.combo || r.date);

                    allRows.push(...rows);
                    console.log(`✓ "${file.name}" [${sheetType}] — ${rows.length} rows`);

                } catch (err) {
                    skipped.push(`"${file.name}" — ${err.message}`);
                }
            }

            if (allRows.length === 0 && skipped.length > 0) {
                throw new Error('No data could be extracted from any file:\n\n' + skipped.join('\n'));
            }

            setProgress(92, 'Removing duplicates & checking Old/New conflicts…');
            const { dataRows, conflictRows, conflicts, duplicatesRemoved } =
                dedupeAndCheckConflicts(allRows);

            setProgress(95, 'Generating Excel workbook…');
            _workbook = buildWorkbook(dataRows, conflictRows);

            setProgress(100, 'Done!');
            $('siteIdRowCount').textContent      = dataRows.length;
            $('siteIdDupeRemoved').textContent   = duplicatesRemoved;
            $('siteIdConflictCount').textContent = conflicts.length;
            $('siteIdResultsSection').hidden     = false;
            renderOldNewPanel(conflicts);

            // Detect JCs paired with more than one site, suppressing conflicts
            // where every source file is an old-tracking file.
            const dupes = [...jcTracker.values()].filter(e => {
                if (e.sites.size <= 1) return false;
                const allOld = [...e.sites.values()].every(fileSet =>
                    [...fileSet].every(fname => /old/i.test(fname))
                );
                return !allOld;
            });
            renderDuplicateJcPanel(dupes);

            $('siteIdResultsSection').scrollIntoView({ behavior: 'smooth', block: 'start' });

            if (skipped.length > 0) {
                console.warn('Skipped files:\n' + skipped.join('\n'));
                alert(`⚠ ${skipped.length} file(s) could not be processed:\n\n${skipped.join('\n')}`);
            }

        } catch (err) {
            console.error(err);
            hideProgress();
            alert(`Site ID-JC processing failed:\n\n${err.message}`);
        }
    }

    /* ── Public init — called once by app.js ──────────────────── */
    function init() {
        FileHandler.setupDropZone(
            $('siteIdDropZone'),
            $('siteIdInput'),
            (files, opts) => {
                if (opts && opts.replace) _files.length = 0;   // Load My Files
                files.forEach(f => {
                    if (!_files.find(e => e.name === f.name && e.size === f.size)) {
                        _files.push(f);
                    }
                });
                renderFiles();
                flashCardBar();
                processAll();
            },
            true   // multiple files
        );

        $('siteIdDownloadBtn').addEventListener('click', () => {
            if (!_workbook) return;
            const now      = new Date();
            const datePart = [
                now.getFullYear(),
                String(now.getMonth() + 1).padStart(2, '0'),
                String(now.getDate()).padStart(2, '0'),
            ].join('');
            XLSX.writeFile(_workbook, `SiteID_JC_${datePart}.xlsx`);
        });
    }

    /* ── Reset ────────────────────────────────────────────────── */
    function reset() {
        _files    = [];
        _workbook = null;
        renderFiles();
        $('siteIdInput').value              = '';
        $('siteIdResultsSection').hidden    = true;
        $('siteIdProgressSection').hidden   = true;
        $('siteIdDuplicateJcPanel').hidden  = true;
        $('siteIdOldNewPanel').hidden       = true;
    }

    /* ── Public API ───────────────────────────────────────────── */
    return { init, reset };

})();
