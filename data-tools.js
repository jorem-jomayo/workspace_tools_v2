// Data tools for Workspace Tools V2: For Summary Template, Email Lookup, Get Reference Code, PIF NEW ENDO Mapper.
// Ported from the Data Utilities project. Each tool keeps its own scope and uses an id prefix
// (sm- summary, em- email, rc- reference code, pe- PIF NEW ENDO) so nothing clashes with the other tools.
(function () {
  "use strict";

  const esc = (value) => String(value ?? "").replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  // Local date as YYYY-MM-DD (toISOString() is UTC and gives the previous day in the early morning in Manila).
  const localISODate = (d) =>
    `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;

  // ───────── For Summary Template ─────────
  // ── summary tool logic ──
        (function() {
            // -------- Output column definitions --------
            const baseOutputColumns = [
                { key: 'uniq', label: 'uniq' },
                { key: 'account', label: 'ACCOUNT NUMBER' },
                { key: 'bank', label: 'BANK' },
                { key: 'placement', label: 'PLACEMENT' },
                { key: 'chCode', label: 'CH CODE' },
                { key: 'chName', label: 'CH NAME' },
                { key: 'addType', label: 'ADD TYPE' },
                { key: 'address', label: 'ADDRESS' },
                { key: 'area', label: 'AREA' },
                { key: 'municipality', label: 'MUNICIPALITY' },
                { key: 'brgy', label: 'BRGY' },
                { key: 'finalArea', label: 'FINAL AREA' }, // always empty
                { key: 'dlType', label: 'DL TYPE' },
                { key: 'refCode', label: 'REFERENCE CODE' },
                { key: 'autoDate', label: 'AUTOFIELD DATE' },
                { key: 'obPrincipal', label: 'OB/PRINCIPAL' },
                { key: 'amountDue', label: 'AMOUNT DUE' },
                { key: 'endoDate', label: 'ENDO DATE' },
                { key: 'accountType', label: 'ACCOUNT TYPE' },
                { key: 'remarks', label: 'REMARKS' },
                { key: 'poutDate', label: 'POUT DATE' }
            ];

            const cbsExtraColumns = [
                { key: 'agentCode', label: 'AGENT CODE' },
                { key: 'agentName', label: 'AGENT NAME' }
            ];

            // -------- Input field detection patterns --------
            const fieldPatterns = {
                account: ['account number', 'account', 'acct#', 'acct'],
                chName: ['ch name', 'name', 'customer name', 'borrower'],
                addrType: ['addr type', 'address type', 'add type'],
                address: ['address'],
                area: ['area'],
                municipality: ['municipality', 'mun', 'city', 'municipality/city'],
                pulloutDate: ['pullout date', 'pout date', 'pull out date', 'pull-out date'],
                ob: ['ob', 'outstanding balance', 'principal', 'ob/principal'],
                amountDue: ['amount due', 'due amount'],
                endoDate: ['endo date', 'endorsement date'],
                agentCode: ['agent code', 'agent #', 'agent no'],
                agentName: ['agent name', 'agent']
            };

            // -------- Helper: normalize header string --------
            function normalizeHeader(str) {
                return str.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
            }

            // -------- Detect column indices from header row --------
            function detectColumns(headers) {
                const indices = {};
                const normalizedHeaders = headers.map(h => normalizeHeader(h));

                for (const [field, patterns] of Object.entries(fieldPatterns)) {
                    for (const pattern of patterns) {
                        const normPattern = normalizeHeader(pattern);
                        const idx = normalizedHeaders.findIndex(h => h === normPattern);
                        if (idx !== -1) {
                            indices[field] = idx;
                            break;
                        }
                    }
                }

                // UID: assume first column (0) unless we find 'uid' or 'ch code'
                const uidIdx = normalizedHeaders.findIndex(h => h === 'uid' || h === 'chcode' || h === 'reference');
                indices.uid = uidIdx !== -1 ? uidIdx : 0;

                return indices;
            }

            // -------- Transformations --------
            function normalizeUpper(str) {
                if (!str || str.trim() === '') return '';
                return str
                    .toUpperCase()
                    .replace(/Ñ/g, 'N')
                    .replace(/ñ/g, 'N');
            }

            function transformAddrType(val) {
                if (val === 'Primary') return 'PRIMARY ADDRESS';
                if (val === 'Collateral') return 'SECONDARY ADDRESS';
                return val;
            }

            function transformArea(val) {
                if (!val) return '';
                const norm = normalizeUpper(val);
                const ncrRegex = /^(FIRST|SECOND|THIRD|FOURTH)\s+DISTRICT\s+NCR$/;
                if (ncrRegex.test(norm)) {
                    return 'NCR';
                }
                return norm;
            }

            function transformMunicipality(val) {
                if (!val) return '';
                let norm = normalizeUpper(val);
                if (norm !== 'QUEZON CITY') {
                    norm = norm.replace(/\s*CITY\s*$/, '').trim();
                }
                return norm;
            }

            // -------- Main state --------
            let processedData = []; // array of { mapped: {...}, changes: {...}, hasChanges: bool }
            let totalChanges = 0;
            let showChangesOnly = false;
            let searchTerm = '';
            let rawRows = null; // array of arrays
            let headerRow = null;
            let columnIndices = {}; // mapping field -> index

            // -------- Get output columns based on current bank --------
            function getOutputColumns() {
                const bank = document.getElementById('sm-bankSelect').value;
                if (bank === 'CBS HOUSING LOAN') {
                    return [...baseOutputColumns, ...cbsExtraColumns];
                }
                return baseOutputColumns;
            }

            // -------- Apply settings and re-process --------
            function getDefaults() {
                const bank = document.getElementById('sm-bankSelect').value;
                const placement = document.getElementById('sm-placementSelect').value;
                const dlType = document.getElementById('sm-dlTypeSelect').value;
                const remarks = document.getElementById('sm-remarksSelect').value;
                let autoDate = document.getElementById('sm-autoDateInput').value;
                if (!autoDate) {
                    const today = new Date();
                    autoDate = localISODate(today);
                    document.getElementById('sm-autoDateInput').value = autoDate;
                }
                return { bank, placement, dlType, remarks, autoDate };
            }

            function processRows() {
                if (!rawRows || rawRows.length < 2) {
                    alert('No data loaded.');
                    return;
                }

                headerRow = rawRows[0];
                const dataRows = rawRows.slice(1).filter(row => row.some(cell => cell !== undefined && cell !== ''));
                if (dataRows.length === 0) {
                    alert('No data rows found.');
                    return;
                }

                columnIndices = detectColumns(headerRow);
                const defaults = getDefaults();

                processedData = dataRows.map((row) => {
                    const get = (field) => {
                        const idx = columnIndices[field];
                        if (idx !== undefined && idx < row.length) {
                            return row[idx] !== undefined ? String(row[idx]).trim() : '';
                        }
                        return '';
                    };

                    // Extract raw values
                    const uid = get('uid') || row[0] || '';
                    const account = get('account');
                    const chName = get('chName');
                    const addrTypeRaw = get('addrType');
                    const address = get('address');
                    const areaRaw = get('area');
                    const municipalityRaw = get('municipality');
                    const pulloutDate = get('pulloutDate');
                    const ob = get('ob');
                    const amountDue = get('amountDue');
                    const endoDate = get('endoDate');
                    const agentCode = get('agentCode');
                    const agentName = get('agentName');

                    // Apply transformations
                    const newAddrType = transformAddrType(addrTypeRaw);
                    const newArea = transformArea(areaRaw);
                    const newMunicipality = transformMunicipality(municipalityRaw);

                    // Track changes
                    const changes = {};
                    if (newAddrType !== addrTypeRaw && addrTypeRaw !== '') {
                        changes.addType = { from: addrTypeRaw, to: newAddrType };
                    }
                    if (newArea !== areaRaw && areaRaw !== '') {
                        changes.area = { from: areaRaw, to: newArea };
                    }
                    if (newMunicipality !== municipalityRaw && municipalityRaw !== '') {
                        changes.municipality = { from: municipalityRaw, to: newMunicipality };
                    }

                    // Build mapped output
                    const mapped = {
                        uniq: uid + newAddrType,
                        account: account,
                        bank: defaults.bank,
                        placement: defaults.placement,
                        chCode: uid,
                        chName: chName,
                        addType: newAddrType,
                        address: address,
                        area: newArea,
                        municipality: newMunicipality,
                        brgy: '',
                        finalArea: '', // always empty
                        dlType: defaults.dlType,
                        refCode: '',
                        autoDate: defaults.autoDate,
                        obPrincipal: ob || '',
                        amountDue: amountDue || '',
                        endoDate: endoDate || '',
                        accountType: '',
                        remarks: defaults.remarks,
                        poutDate: pulloutDate || ''
                    };

                    // Add agent fields if present (they will be ignored if not CBS)
                    if (agentCode !== undefined) mapped.agentCode = agentCode;
                    if (agentName !== undefined) mapped.agentName = agentName;

                    const hasChanges = Object.keys(changes).length > 0;
                    return { mapped, changes, hasChanges };
                });

                totalChanges = 0;
                processedData.forEach(p => {
                    totalChanges += Object.keys(p.changes).length;
                });

                document.getElementById('sm-rowCount').textContent = processedData.length;
                document.getElementById('sm-changeCount').textContent = totalChanges;
                document.getElementById('sm-tableWrapper').style.display = 'block';
                render();
            }

            // -------- Render table --------
            function render() {
                const thead = document.getElementById('sm-tableHead');
                const tbody = document.getElementById('sm-tableBody');

                const cols = getOutputColumns();
                thead.innerHTML = `<tr>${cols.map(c => `<th>${c.label}</th>`).join('')}</tr>`;

                let data = processedData;
                if (showChangesOnly) {
                    data = data.filter(d => d.hasChanges);
                }
                if (searchTerm.trim() !== '') {
                    const term = searchTerm.trim().toLowerCase();
                    data = data.filter(d => {
                        return Object.values(d.mapped).some(val =>
                            String(val).toLowerCase().includes(term)
                        );
                    });
                }

                if (data.length === 0) {
                    tbody.innerHTML = `<tr><td colspan="${cols.length}" style="text-align:center;padding:40px;color:var(--muted);">
                        No records match your filter.
                    </td></tr>`;
                    return;
                }

                let rowsHtml = '';
                data.forEach((item) => {
                    const row = item.mapped;
                    const changes = item.changes;
                    const rowClass = item.hasChanges ? 'highlight-row' : '';

                    let cellsHtml = '';
                    cols.forEach((col) => {
                        const val = row[col.key] !== undefined ? row[col.key] : '';
                        const displayVal = String(val);
                        const isChanged = !!changes[col.key];
                        const cellClass = isChanged ? 'cell-changed' : '';
                        cellsHtml += `<td>${isChanged ? '<span class="' + cellClass + '">' : ''}${esc(displayVal)}${isChanged ? '</span>' : ''}</td>`;
                    });

                    rowsHtml += `<tr class="${rowClass}">${cellsHtml}</tr>`;
                });

                tbody.innerHTML = rowsHtml;
                document.getElementById('sm-rowCount').textContent = data.length;
                document.getElementById('sm-changeCount').textContent = totalChanges;
            }

            // -------- Apply settings (re-process with new defaults) --------
            function applySettings() {
                if (!rawRows || rawRows.length === 0) {
                    alert('No data loaded. Please load a file first.');
                    return;
                }
                processRows();
            }

            // -------- Load data from file --------
            function loadData() {
                const fileInput = document.getElementById('sm-fileInput');
                if (fileInput.files.length === 0) {
                    alert('Please select an Excel (.xlsx / .xls) or CSV file.');
                    return;
                }

                const file = fileInput.files[0];
                const name = file.name.toLowerCase();

                if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
                    const reader = new FileReader();
                    reader.onload = function(e) {
                        try {
                            const data = new Uint8Array(e.target.result);
                            const workbook = XLSX.read(data, { type: 'array' });
                            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                            const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                            if (rows.length < 2) {
                                alert('Excel file must have at least a header row and one data row.');
                                return;
                            }
                            const filtered = rows.filter(row => row.some(cell => cell !== undefined && cell !== ''));
                            rawRows = filtered;
                            processRows();
                        } catch (err) {
                            alert('Error reading Excel file: ' + err.message);
                        }
                    };
                    reader.readAsArrayBuffer(file);
                } else {
                    const reader = new FileReader();
                    reader.onload = function(e) {
                        const content = e.target.result;
                        parseTextData(content);
                    };
                    reader.readAsText(file);
                }
            }

            function parseTextData(text) {
                let delimiter = ',';
                if (text.includes('\t')) {
                    delimiter = '\t';
                }
                const lines = text.split(/\r?\n/).filter(line => line.trim() !== '');
                if (lines.length < 2) {
                    alert('Data must have at least a header row and one data row.');
                    return;
                }
                const rows = lines.map(line => line.split(delimiter).map(cell => cell.trim()));
                const maxCols = rows.reduce((max, row) => Math.max(max, row.length), 0);
                const padded = rows.map(row => {
                    while (row.length < maxCols) row.push('');
                    return row;
                });
                rawRows = padded;
                processRows();
            }

            // -------- Reset --------
            function resetAll() {
                document.getElementById('sm-fileInput').value = '';
                document.getElementById('sm-tableWrapper').style.display = 'none';
                processedData = [];
                totalChanges = 0;
                showChangesOnly = false;
                searchTerm = '';
                rawRows = null;
                headerRow = null;
                columnIndices = {};
                document.getElementById('sm-searchInput').value = '';
                document.getElementById('sm-toggleChangesBtn').innerHTML = '<svg class="i" aria-hidden="true"><use href="#i-search"/></svg> Show changes only';
                document.getElementById('sm-rowCount').textContent = '0';
                document.getElementById('sm-changeCount').textContent = '0';
            }

            // -------- Export --------
            function exportExcel() {
                if (processedData.length === 0) {
                    alert('No data to export.');
                    return;
                }

                let data = processedData;
                if (showChangesOnly) data = data.filter(d => d.hasChanges);
                if (searchTerm.trim() !== '') {
                    const term = searchTerm.trim().toLowerCase();
                    data = data.filter(d => {
                        return Object.values(d.mapped).some(val =>
                            String(val).toLowerCase().includes(term)
                        );
                    });
                }

                if (data.length === 0) {
                    alert('No data to export.');
                    return;
                }

                let autoDate = document.getElementById('sm-autoDateInput').value;
                if (!autoDate) {
                    const today = new Date();
                    autoDate = localISODate(today);
                }
                const dateParts = autoDate.split('-');
                const dateFormatted = `${dateParts[1]}-${dateParts[2]}-${dateParts[0]}`;

                const bank = document.getElementById('sm-bankSelect').value || 'NO_BANK';
                const remarks = document.getElementById('sm-remarksSelect').value || 'NO_REMARKS';
                const clean = (str) => str.replace(/[^a-zA-Z0-9\-_\s]/g, '').trim();
                const fileName = `SUMMARY ${clean(bank)} ${clean(remarks)} ${dateFormatted}.xlsx`;

                const cols = getOutputColumns();
                const header = cols.map(c => c.label);
                const rows = data.map(item => {
                    return cols.map(c => {
                        let val = item.mapped[c.key] !== undefined ? item.mapped[c.key] : '';
                        if (c.key === 'autoDate' && val) {
                            const parts = String(val).split('-');
                            if (parts.length === 3) {
                                val = `${parts[1]}-${parts[2]}-${parts[0]}`;
                            }
                        }
                        return val;
                    });
                });

                const wsData = [header, ...rows];
                const ws = XLSX.utils.aoa_to_sheet(wsData);

                const range = XLSX.utils.decode_range(ws['!ref']);
                for (let R = range.s.r; R <= range.e.r; R++) {
                    for (let C = range.s.c; C <= range.e.c; C++) {
                        const addr = XLSX.utils.encode_cell({ r: R, c: C });
                        if (!ws[addr]) continue;
                        if (!ws[addr].s) ws[addr].s = {};
                        ws[addr].s.font = { name: 'Calibri', sz: 9 };
                    }
                }

                ws['!cols'] = cols.map(c => ({ wch: Math.max(c.label.length * 1.2, 12) }));

                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, 'SUMMARY');

                const wbout = XLSX.write(wb, {
                    bookType: 'xlsx',
                    type: 'array',
                    cellStyles: true
                });

                // The free SheetJS build does not write cell fonts, so set the default font size (9) in styles.xml.
                JSZip.loadAsync(wbout).then(function(zip) {
                    const stylesFile = zip.file('xl/styles.xml');
                    if (!stylesFile) throw new Error('styles.xml not found');
                    return stylesFile.async('string').then(function(xml) {
                        xml = xml.replace(/<sz val="[^"]+"\s*\/>/, '<sz val="9"/>');
                        zip.file('xl/styles.xml', xml);
                        return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
                    });
                }).catch(function() {
                    return new Blob([wbout], { type: 'application/octet-stream' });
                }).then(function(blob) {
                    const link = document.createElement('a');
                    link.href = URL.createObjectURL(blob);
                    link.download = fileName;
                    link.click();
                    setTimeout(function() { URL.revokeObjectURL(link.href); }, 1000);
                });
            }

            // -------- Event listeners --------
            document.getElementById('sm-todayBtn').addEventListener('click', function() {
                const today = new Date();
                const dateStr = localISODate(today);
                document.getElementById('sm-autoDateInput').value = dateStr;
            });

            (function setDefaultDate() {
                const today = new Date();
                const dateStr = localISODate(today);
                document.getElementById('sm-autoDateInput').value = dateStr;
            })();

            document.getElementById('sm-loadBtn').addEventListener('click', loadData);
            document.getElementById('sm-resetBtn').addEventListener('click', resetAll);
            document.getElementById('sm-applySettingsBtn').addEventListener('click', applySettings);

            document.getElementById('sm-searchInput').addEventListener('input', (e) => {
                searchTerm = e.target.value;
                render();
            });

            document.getElementById('sm-toggleChangesBtn').addEventListener('click', () => {
                showChangesOnly = !showChangesOnly;
                document.getElementById('sm-toggleChangesBtn').innerHTML =
                    showChangesOnly ? '<svg class="i" aria-hidden="true"><use href="#i-search"/></svg> Show all rows' : '<svg class="i" aria-hidden="true"><use href="#i-search"/></svg> Show changes only';
                render();
            });

            document.getElementById('sm-exportBtn').addEventListener('click', exportExcel);

            document.getElementById('sm-dateDisplay').textContent = new Date().toLocaleDateString('en-PH', {
                year: 'numeric',
                month: 'short',
                day: 'numeric'
            });

            document.getElementById('sm-tableWrapper').style.display = 'none';
            rawRows = null;
        })();
    


  // ───────── Email Lookup ─────────
  (function() {
        // ── email lookup logic ──
        let areaData = {};
        let areaLoad = null;
        function loadAreaData() {
            if (!areaLoad) {
                areaLoad = fetch('email-areas.json', { cache: 'no-store' })
                    .then(function(r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
                    .then(function(d) { areaData = d; return d; })
                    .catch(function(e) { areaLoad = null; throw e; });
            }
            return areaLoad;
        }


        const textarea = document.getElementById('em-areaInput');
        const searchBtn = document.getElementById('em-searchBtn');
        const clearBtn = document.getElementById('em-clearBtn');
        const copyAllBtn = document.getElementById('em-copyAllBtn');
        const uniqueDisplay = document.getElementById('em-uniqueEmailDisplay');
        const countDisplay = document.getElementById('em-countDisplay');
        const breakdownBody = document.getElementById('em-breakdownBody');

        function normalizeAreas(raw) {
            return raw.split(/[\n,;]+/).map(s => s.trim()).filter(s => s.length > 0);
        }

        function lookupAreas(areaNames) {
            const result = {};
            const allEmails = [];
            const seenAreas = new Set();
            for (let raw of areaNames) {
                const key = raw.toUpperCase().trim();
                if (!key || seenAreas.has(key)) continue;
                seenAreas.add(key);
                const emails = areaData[key];
                if (emails) {
                    result[key] = emails.slice();
                    allEmails.push(...emails);
                } else {
                    result[key] = null;
                }
            }
            return { result, allEmails };
        }

        function render(areaLookup) {
            const { result, allEmails } = areaLookup;
            const unique = [...new Set(allEmails)];
            countDisplay.textContent = `${unique.length} found`;

            if (unique.length === 0) {
                uniqueDisplay.innerHTML = `<span class="empty-state">No matching emails — check your area names.</span>`;
            } else {
                const badges = unique.map(email => `<span class="badge">${esc(email)}</span>`).join(' ');
                uniqueDisplay.innerHTML = badges;
            }

            const keys = Object.keys(result);
            if (keys.length === 0) {
                breakdownBody.innerHTML = `<tr><td colspan="2" style="color:var(--muted); text-align:center;">No areas processed</td></tr>`;
                return;
            }
            let rows = '';
            for (const key of keys) {
                const emails = result[key];
                if (emails) {
                    const uniqueEmails = [...new Set(emails)];
                    rows += `<tr><td class="area-name">${esc(key)}</td><td class="area-emails">${esc(uniqueEmails.join(', '))}</td></tr>`;
                } else {
                    rows += `<tr><td class="area-name">${esc(key)}</td><td style="color:var(--red);">Area not found</td></tr>`;
                }
            }
            breakdownBody.innerHTML = rows;
        }

        function processInput() {
            const raw = textarea.value;
            const areaNames = normalizeAreas(raw);
            if (areaNames.length === 0) {
                countDisplay.textContent = '0 found';
                uniqueDisplay.innerHTML = `<span class="empty-state">Please enter at least one area name.</span>`;
                breakdownBody.innerHTML = `<tr><td colspan="2" style="color:var(--muted); text-align:center;">No areas entered</td></tr>`;
                return;
            }
            loadAreaData().then(function() {
                render(lookupAreas(areaNames));
            }).catch(function(err) {
                countDisplay.textContent = '0 found';
                uniqueDisplay.innerHTML = '<span class="empty-state">Could not load email-areas.json (' + esc(err.message) + '). Put the file next to index.html.</span>';
                breakdownBody.innerHTML = '<tr><td colspan="2" style="color:var(--muted); text-align:center;">No data</td></tr>';
            });
        }

        searchBtn.addEventListener('click', processInput);
        textarea.addEventListener('keydown', (e) => {
            if (e.key === 'Enter' && e.ctrlKey) {
                e.preventDefault();
                processInput();
            }
        });

        clearBtn.addEventListener('click', () => {
            textarea.value = '';
            countDisplay.textContent = '0 found';
            uniqueDisplay.innerHTML = `<span class="empty-state">Paste areas above and click “Get Emails”</span>`;
            breakdownBody.innerHTML = `<tr><td colspan="2" style="color:var(--muted); text-align:center;">No data yet</td></tr>`;
        });

        copyAllBtn.addEventListener('click', () => {
            const badges = uniqueDisplay.querySelectorAll('.badge');
            if (badges.length === 0) {
                alert('No emails to copy. Please search for areas first.');
                return;
            }
            const emails = Array.from(badges).map(b => b.textContent.trim());
            const text = emails.join(', ');
            navigator.clipboard.writeText(text).then(() => {
                const old = copyAllBtn.innerHTML;
                copyAllBtn.textContent = 'Copied!';
                setTimeout(() => copyAllBtn.innerHTML = old, 1500);
            }).catch(() => {
                alert('Copy failed. You can manually select and copy the emails.');
            });
        });
    

        })();

  // ───────── Get Reference Code ─────────
  // ── reference code logic ──
        (function() {
            'use strict';

            const uploadArea = document.getElementById('rc-uploadArea');
            const fileInput = document.getElementById('rc-fileInput');
            const fileInfo = document.getElementById('rc-fileInfo');
            const fileName = document.getElementById('rc-fileName');
            const fileSize = document.getElementById('rc-fileSize');
            const rowStats = document.getElementById('rc-rowStats');
            const removeFileBtn = document.getElementById('rc-removeFileBtn');
            const dataTable = document.getElementById('rc-dataTable');
            const tableHead = document.getElementById('rc-tableHead');
            const tableBody = document.getElementById('rc-tableBody');

            const searchBox = document.getElementById('rc-searchBox');
            const uniqSearchInput = document.getElementById('rc-uniqSearchInput');
            const uniqSearchBtn = document.getElementById('rc-uniqSearchBtn');
            const searchResult = document.getElementById('rc-searchResult');

            let rawData = [];
            let headers = [];
            let processedData = [];
            let processedHeaders = [];
            let docCodeIdx = -1;
            let dlCodeIdx = -1;
            let uniqIdx = -1;
            let lastFoundRows = [];

            const EXPECTED_COLS = [
                'Client', 'Doc Code', 'DL Code', 'Name', 'Address',
                'Final Area', 'Processed At', 'Processed By', 'Output Format'
            ];

            function showToast(msg, duration = 3000) {
                const toast = document.getElementById('rc-toast');
                toast.textContent = msg;
                toast.classList.add('show');
                clearTimeout(toast._hide);
                toast._hide = setTimeout(() => toast.classList.remove('show'), duration);
            }

            function formatFileSize(bytes) {
                if (bytes < 1024) return bytes + ' B';
                if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
                return (bytes / 1048576).toFixed(1) + ' MB';
            }

            function normalizeHeader(h) {
                if (h === undefined || h === null) return '';
                return String(h).trim();
            }

            function detectAddressType(docCode) {
                if (docCode === undefined || docCode === null) return '';
                const str = String(docCode).toLowerCase();
                if (str.includes('p')) return 'primary address';
                if (str.includes('s')) return 'secondary address';
                return '';
            }

            function processData(dataRows, headerRow) {
                const colMap = {};
                headerRow.forEach((h, idx) => {
                    const normalized = normalizeHeader(h);
                    colMap[normalized] = idx;
                });

                const missing = EXPECTED_COLS.filter(col => !(col in colMap));
                if (missing.length > 0) {
                    showToast(`Missing columns: ${missing.join(', ')}. Please check your file.`, 4000);
                    return null;
                }

                const docCodeIdxLocal = colMap['Doc Code'];
                const dlCodeIdxLocal = colMap['DL Code'];

                const newHeaders = [...headerRow, 'Address Type', 'UNIQ'];

                const newRows = dataRows.map(row => {
                    const rowData = [...row];
                    while (rowData.length < headerRow.length) rowData.push('');

                    const docCode = rowData[docCodeIdxLocal] || '';
                    const dlCode = rowData[dlCodeIdxLocal] || '';

                    const addressType = detectAddressType(docCode);
                    const uniq = dlCode + addressType;

                    rowData.push(addressType);
                    rowData.push(uniq);

                    return rowData;
                });

                return {
                    headers: newHeaders,
                    rows: newRows,
                    docCodeIdx: docCodeIdxLocal,
                    dlCodeIdx: dlCodeIdxLocal,
                    uniqIdx: newHeaders.length - 1
                };
            }

            function renderTable(headers, rows) {
                if (rows && rows.length > 0) {
                    rowStats.textContent = `${rows.length} rows · ${headers.length} columns`;
                } else {
                    rowStats.textContent = '';
                }
            }

            function loadFile(file) {
                const reader = new FileReader();

                reader.onload = function(e) {
                    try {
                        const data = new Uint8Array(e.target.result);
                        const workbook = XLSX.read(data, { type: 'array', cellDates: true });

                        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                        const json = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });

                        if (!json || json.length === 0) {
                            showToast('The file appears empty.', 2500);
                            return;
                        }

                        const headerRow = json[0].map(h => normalizeHeader(h));
                        const dataRows = json.slice(1);

                        const numCols = headerRow.length;
                        const cleanedRows = dataRows.map(row => {
                            const r = [...row];
                            while (r.length < numCols) r.push('');
                            return r.slice(0, numCols);
                        });

                        rawData = cleanedRows;
                        headers = headerRow;

                        const result = processData(cleanedRows, headerRow);
                        if (!result) return;

                        processedHeaders = result.headers;
                        processedData = result.rows;
                        docCodeIdx = result.docCodeIdx;
                        dlCodeIdx = result.dlCodeIdx;
                        uniqIdx = result.uniqIdx;

                        fileName.textContent = file.name;
                        fileSize.textContent = formatFileSize(file.size);
                        fileInfo.classList.add('visible');
                        searchBox.classList.add('visible');

                        renderTable(processedHeaders, processedData);

                        uniqSearchBtn.disabled = false;
                        searchResult.classList.remove('visible');
                        searchResult.innerHTML = '';
                        lastFoundRows = [];

                        showToast(`Loaded "${file.name}" — ${processedData.length} rows processed`, 2500);

                    } catch (err) {
                        console.error(err);
                        showToast('Error reading file: ' + err.message, 3000);
                    }
                };

                reader.onerror = function() {
                    showToast('Error reading file.', 2500);
                };

                reader.readAsArrayBuffer(file);
            }

            function resetAll() {
                rawData = [];
                headers = [];
                processedData = [];
                processedHeaders = [];
                docCodeIdx = -1;
                dlCodeIdx = -1;
                uniqIdx = -1;
                lastFoundRows = [];
                fileInfo.classList.remove('visible');
                searchBox.classList.remove('visible');
                fileInput.value = '';
                rowStats.textContent = '';
                tableHead.innerHTML = '';
                tableBody.innerHTML = '';
                uniqSearchBtn.disabled = true;
                searchResult.classList.remove('visible');
                searchResult.innerHTML = '';
                uniqSearchInput.value = '';
            }

            function findDocByUniq() {
                const rawInput = uniqSearchInput.value;
                const uniqList = rawInput.split(/[\n,]+/)
                    .map(s => s.trim())
                    .filter(s => s.length > 0);

                if (uniqList.length === 0) {
                    showToast('Please paste at least one UNIQ value.', 1500);
                    return;
                }

                if (processedData.length === 0 || uniqIdx === -1) {
                    showToast('No data loaded. Please upload a file first.', 2000);
                    return;
                }

                const uniqMap = new Map();
                for (const row of processedData) {
                    const uniqVal = row[uniqIdx] !== undefined ? String(row[uniqIdx]) : '';
                    const key = uniqVal.toLowerCase();
                    if (!uniqMap.has(key)) {
                        uniqMap.set(key, row);
                    }
                }

                const foundRows = [];
                let foundCount = 0;
                let rowsHtml = '';

                for (const uniq of uniqList) {
                    const row = uniqMap.get(uniq.toLowerCase());
                    if (row) {
                        const docCode = row[docCodeIdx] !== undefined ? String(row[docCodeIdx]) : '';
                        const dlCode = row[dlCodeIdx] !== undefined ? String(row[dlCodeIdx]) : '';
                        const addressType = row[uniqIdx - 1] !== undefined ? String(row[uniqIdx - 1]) : '';
                        const reconstructed = dlCode + addressType;
                        const matchExact = (reconstructed.toLowerCase() === uniq.toLowerCase());

                        foundRows.push({ uniq, docCode, dlCode, addressType, reconstructed, matchExact });
                        foundCount++;

                        rowsHtml += `
                            <tr>
                                <td class="uniq-cell">${esc(uniq)}</td>
                                <td class="dl-code-cell">${esc(dlCode)}</td>
                                <td class="addr-type-cell">${esc(addressType)}</td>
                                <td class="doc-code-cell">${esc(docCode)}</td>
                                <td>
                                    <span class="status-found">Found</span>
                                    ${matchExact ? ' <span class="match-badge">✓ verified</span>' : ' <span style="color:var(--warn);font-size:0.7rem;">mismatch</span>'}
                                </td>
                            </tr>
                        `;
                    } else {
                        rowsHtml += `
                            <tr>
                                <td class="uniq-cell">${esc(uniq)}</td>
                                <td>—</td>
                                <td>—</td>
                                <td>—</td>
                                <td><span class="status-missing">Not found</span></td>
                            </tr>
                        `;
                    }
                }

                lastFoundRows = foundRows;
                const hasResults = foundRows.length > 0;

                let resultsHtml = `
                    <div class="results-header">
                        <span class="title">Results (${uniqList.length} entries · ${foundCount} found)</span>
                        <div style="display:flex;flex-wrap:wrap;gap:0.4rem;align-items:center;">
                            <div class="copy-btn-group">
                                <button class="copy-btn both-btn" id="rc-copyBothBtn" ${!hasResults ? 'disabled' : ''}>
                                    <svg class="i" aria-hidden="true"><use href="#i-copy"/></svg> Both
                                </button>
                                <button class="copy-btn uniq-btn" id="rc-copyUniqBtn" ${!hasResults ? 'disabled' : ''}>
                                    <svg class="i" aria-hidden="true"><use href="#i-copy"/></svg> UNIQ
                                </button>
                                <button class="copy-btn doc-btn" id="rc-copyDocBtn" ${!hasResults ? 'disabled' : ''}>
                                    <svg class="i" aria-hidden="true"><use href="#i-copy"/></svg> Doc Code
                                </button>
                            </div>
                            <span class="refresh-note">Click "Find All" to refresh</span>
                        </div>
                    </div>
                    <table class="result-table">
                        <thead>
                            <tr>
                                <th>UNIQ (searched)</th>
                                <th>DL Code</th>
                                <th>Address Type</th>
                                <th>→ Doc Code</th>
                                <th>Status</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${rowsHtml}
                        </tbody>
                    </table>
                    <div class="summary">
                        <span>Found <strong>${foundCount}</strong> out of <strong>${uniqList.length}</strong> entries.
                        ${foundCount < uniqList.length ? ' Check spelling of missing values.' : ''}
                        ${foundCount > 0 ? ' ✓ matched.' : ''}</span>
                    </div>
                `;

                searchResult.classList.remove('slide-down');
                void searchResult.offsetWidth;
                searchResult.innerHTML = resultsHtml;
                searchResult.classList.add('visible');
                searchResult.classList.add('slide-down');

                document.getElementById('rc-copyBothBtn')?.addEventListener('click', () => copyResults('both'));
                document.getElementById('rc-copyUniqBtn')?.addEventListener('click', () => copyResults('uniq'));
                document.getElementById('rc-copyDocBtn')?.addEventListener('click', () => copyResults('doc'));
            }

            function copyResults(mode) {
                if (lastFoundRows.length === 0) {
                    showToast('No results to copy.', 1500);
                    return;
                }

                let text = '';
                let label = '';

                if (mode === 'both') {
                    for (const item of lastFoundRows) {
                        text += `${item.uniq}\t${item.docCode}\n`;
                    }
                    label = `${lastFoundRows.length} pairs`;
                } else if (mode === 'uniq') {
                    for (const item of lastFoundRows) {
                        text += `${item.uniq}\n`;
                    }
                    label = `${lastFoundRows.length} UNIQ values`;
                } else if (mode === 'doc') {
                    for (const item of lastFoundRows) {
                        text += `${item.docCode}\n`;
                    }
                    label = `${lastFoundRows.length} Doc Codes`;
                }

                let btnId = '';
                if (mode === 'both') btnId = 'rc-copyBothBtn';
                else if (mode === 'uniq') btnId = 'rc-copyUniqBtn';
                else if (mode === 'doc') btnId = 'rc-copyDocBtn';

                if (navigator.clipboard && navigator.clipboard.writeText) {
                    navigator.clipboard.writeText(text)
                        .then(() => {
                            showToast(`Copied ${label} to clipboard!`, 2000);
                            flashCopyButton(btnId);
                        })
                        .catch(() => {
                            fallbackCopy(text, btnId, label);
                        });
                } else {
                    fallbackCopy(text, btnId, label);
                }
            }

            function fallbackCopy(text, btnId, label) {
                const textarea = document.createElement('textarea');
                textarea.value = text;
                document.body.appendChild(textarea);
                textarea.select();
                try {
                    document.execCommand('copy');
                    showToast(`Copied ${label} to clipboard!`, 2000);
                    flashCopyButton(btnId);
                } catch (err) {
                    showToast('Failed to copy. Please copy manually.', 2000);
                }
                document.body.removeChild(textarea);
            }

            function flashCopyButton(btnId) {
                if (!btnId) return;
                const btn = document.getElementById(btnId);
                if (btn) {
                    const originalHTML = btn.innerHTML;
                    btn.textContent = 'Copied!';
                    btn.classList.add('copied');
                    setTimeout(() => {
                        btn.innerHTML = originalHTML;
                        btn.classList.remove('copied');
                    }, 2000);
                }
            }

            uploadArea.addEventListener('click', function(e) {
                if (e.target.tagName !== 'INPUT') {
                    fileInput.click();
                }
            });

            uploadArea.addEventListener('dragover', function(e) {
                e.preventDefault();
                this.classList.add('dragover');
            });

            uploadArea.addEventListener('dragleave', function(e) {
                e.preventDefault();
                this.classList.remove('dragover');
            });

            uploadArea.addEventListener('drop', function(e) {
                e.preventDefault();
                this.classList.remove('dragover');
                const files = e.dataTransfer.files;
                if (files.length > 0) {
                    const file = files[0];
                    const ext = file.name.split('.').pop().toLowerCase();
                    if (['xlsx', 'xls', 'csv'].includes(ext)) {
                        loadFile(file);
                    } else {
                        showToast('Please drop an Excel or CSV file.', 2500);
                    }
                }
            });

            fileInput.addEventListener('change', function() {
                if (this.files.length > 0) {
                    loadFile(this.files[0]);
                }
            });

            removeFileBtn.addEventListener('click', function() {
                resetAll();
                showToast('File removed.', 1200);
            });

            uniqSearchBtn.addEventListener('click', findDocByUniq);
            uniqSearchInput.addEventListener('keydown', function(e) {
                if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                    e.preventDefault();
                    findDocByUniq();
                }
            });

            resetAll();

            console.log('GET REFERENCE CODE ready — case‑insensitive matching active.');
        })();
    


  // ───────── PIF NEW ENDO Mapper ─────────
          (function() {
            'use strict';

            

            // DOM refs
            const dropZone = document.getElementById('pe-dropZone');
            const fileInput = document.getElementById('pe-fileInput');
            const statusEl = document.getElementById('pe-status');
            const previewArea = document.getElementById('pe-previewArea');
            const previewHead = document.getElementById('pe-previewHead');
            const previewBody = document.getElementById('pe-previewBody');
            const downloadBtn = document.getElementById('pe-downloadBtn');
            const resetBtn = document.getElementById('pe-resetBtn');
            const statsEl = document.getElementById('pe-stats');

            let parsedData = [];
            let sourceFileName = '';

            // ----- Library checks -----
            if (typeof XLSX === 'undefined') {
                setStatus('SheetJS library failed to load. Please check your internet connection.', 'error');
                console.error('XLSX is not defined.');
            }
            if (typeof ExcelJS === 'undefined') {
                setStatus('ExcelJS library failed to load. Please check your internet connection.', 'error');
                console.error('ExcelJS is not defined.');
            }

            function setStatus(msg, type = 'info') {
                statusEl.textContent = msg;
                statusEl.className = 'du-status ' + type;
                console.log('[STATUS]', type, msg);
            }

            // ----- Reset everything -----
            function resetAll() {
                parsedData = [];
                sourceFileName = '';
                previewArea.style.display = 'none';
                previewHead.innerHTML = '';
                previewBody.innerHTML = '';
                statsEl.textContent = 'No data loaded';
                downloadBtn.disabled = true;
                resetBtn.disabled = true;
                fileInput.value = '';
                setStatus('Drop your PIF Excel file here, or click to browse.', 'info');
            }

            // ----- Get today in MM/DD/YYYY -----
            function getTodayMMDDYYYY() {
                const now = new Date();
                const month = String(now.getMonth() + 1).padStart(2, '0');
                const day = String(now.getDate()).padStart(2, '0');
                const year = now.getFullYear();
                return `${month}/${day}/${year}`;
            }

            // ----- Get today in MM-DD-YYYY for file name -----
            function getTodayMMDDYYYYDash() {
                const now = new Date();
                const month = String(now.getMonth() + 1).padStart(2, '0');
                const day = String(now.getDate()).padStart(2, '0');
                const year = now.getFullYear();
                return `${month}-${day}-${year}`;
            }

            // ----- Format date to MM/DD/YYYY (for preview) -----
            function formatToMMDDYYYY(val) {
                if (!val) return '';
                let d = null;
                if (typeof val === 'number') {
                    d = new Date((val - 25569) * 86400 * 1000);
                } else if (typeof val === 'string') {
                    d = new Date(val);
                } else if (val instanceof Date) {
                    d = val;
                }
                if (d && !isNaN(d)) {
                    const month = String(d.getMonth() + 1).padStart(2, '0');
                    const day = String(d.getDate()).padStart(2, '0');
                    const year = d.getFullYear();
                    return `${month}/${day}/${year}`;
                }
                return val ? val.toString() : '';
            }

            // ----- POUT DATE = ENDO DATE + this many days -----
            const PULLOUT_DAYS = 91;

            // ----- Calendar day (year, month, day) of a date cell, whatever form it comes in -----
            function calendarParts(val) {
                if (val === null || val === undefined || val === '') return null;
                if (typeof val === 'number') {
                    const d = new Date((Math.floor(val) - 25569) * 86400000); // Excel serial -> UTC midnight
                    return isNaN(d) ? null : { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate() };
                }
                if (val instanceof Date) {
                    return isNaN(val) ? null : { y: val.getFullYear(), m: val.getMonth(), d: val.getDate() };
                }
                if (typeof val === 'string') {
                    const s = val.trim();
                    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
                    if (m) return { y: +m[1], m: +m[2] - 1, d: +m[3] };
                    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
                    if (m) return { y: +m[3], m: +m[1] - 1, d: +m[2] };
                    const d = new Date(s);
                    return isNaN(d) ? null : { y: d.getFullYear(), m: d.getMonth(), d: d.getDate() };
                }
                return null;
            }

            // ----- ENDO DATE + PULLOUT_DAYS as a Date at UTC midnight (what Excel needs), or null -----
            function calcPullout(endorseRaw) {
                const p = calendarParts(endorseRaw);
                return p ? new Date(Date.UTC(p.y, p.m, p.d + PULLOUT_DAYS)) : null;
            }

            function formatUTC(d) {
                return `${String(d.getUTCMonth() + 1).padStart(2, '0')}/${String(d.getUTCDate()).padStart(2, '0')}/${d.getUTCFullYear()}`;
            }

            // ----- Parse a date value into a Date object -----
            function parseDateValue(val) {
                if (!val) return null;
                if (val instanceof Date && !isNaN(val)) return val;
                if (typeof val === 'number') {
                    const d = new Date((val - 25569) * 86400 * 1000);
                    return !isNaN(d) ? d : null;
                }
                if (typeof val === 'string') {
                    const d = new Date(val);
                    return !isNaN(d) ? d : null;
                }
                return null;
            }

            // ----- Map ACCOUNT_TYPE → DL TYPE -----
            function getDlType(accountType) {
                const at = (accountType || '').trim().toUpperCase();
                if (at === 'FRESH' || at === 'REFRESH' || at === 'CONTINUOUS') {
                    return 'DL1';
                }
                if (at === 'CYCLE 3 CTS' || at === 'CYCLE 3 REM') {
                    return 'DL4';
                }
                return '';
            }

            // ----- Transform source data to SUMMARY rows -----
            function transformToSummary(rows, headers) {
                function findCol(label) {
                    for (let i = 0; i < headers.length; i++) {
                        if (headers[i] && headers[i].trim().toUpperCase() === label.toUpperCase()) {
                            return i;
                        }
                    }
                    return -1;
                }

                const idx = {
                    chCode: findCol('CH CODE'),
                    hlidNo: findCol('HlidNo'),
                    name: findCol('LastName, FirstName MidName'),
                    primaryAddr: findCol('Primary Address'),
                    secondaryAddr: findCol('Secondary Address'),
                    branch: findCol('Branch'),
                    priCity: findCol('PRI CITY/MUNI'),
                    priBrgy: findCol('PRI BRGY'),
                    secCity: findCol('SEC CITY/MUNI'),
                    secBrgy: findCol('SEC BRGY'),
                    reffCode: findCol('REFF CODE'),
                    pulloutDate: findCol('PULLOUT DATE'),
                    outbal: findCol('Outbal'),
                    amountDue: findCol('AmountDue'),
                    endorseDate: findCol('EndorseDate'),
                    accountType: findCol('ACCOUNT_TYPE'),
                };

                const FALLBACK = {
                    chCode: 0,
                    hlidNo: 2,
                    name: 3,
                    primaryAddr: 9,
                    secondaryAddr: 11,
                    branch: 28,
                    priCity: 33,
                    priBrgy: 35,
                    secCity: 34,
                    secBrgy: 36,
                    reffCode: 31,
                    pulloutDate: 25,
                    outbal: 19,
                    amountDue: 18,
                    endorseDate: 17,
                    accountType: 32,
                };
                for (const key in FALLBACK) {
                    if (idx[key] === -1) idx[key] = FALLBACK[key];
                }

                // Collect source rows (skip empty CH CODE)
                const sourceRows = [];
                for (let r = 0; r < rows.length; r++) {
                    const row = rows[r];
                    const chCode = (row[idx.chCode] || '').toString().trim();
                    if (!chCode) continue;
                    sourceRows.push(row);
                }

                if (sourceRows.length === 0) {
                    throw new Error('No data rows found in the source file.');
                }

                function getStr(row, colIdx) {
                    if (colIdx === -1 || colIdx >= row.length) return '';
                    const v = row[colIdx];
                    if (v === null || v === undefined) return '';
                    return v.toString().trim();
                }

                function getNum(row, colIdx) {
                    if (colIdx === -1 || colIdx >= row.length) return '';
                    const v = row[colIdx];
                    if (v === null || v === undefined) return '';
                    if (typeof v === 'number') return v;
                    const str = v.toString().trim().replace(/,/g, '');
                    const num = parseFloat(str);
                    return isNaN(num) ? '' : num;
                }

                const todayStr = getTodayMMDDYYYY();
                const output = [];

                // ---- PRIMARY rows ----
                for (const row of sourceRows) {
                    const chCode = getStr(row, idx.chCode);
                    const hlidNo = getStr(row, idx.hlidNo);
                    const name = getStr(row, idx.name);
                    const branch = getStr(row, idx.branch);
                    const priCity = getStr(row, idx.priCity);
                    const priBrgy = getStr(row, idx.priBrgy);
                    const reffCode = getStr(row, idx.reffCode);
                    const outbal = getNum(row, idx.outbal);
                    const amountDue = getNum(row, idx.amountDue);
                    const accountType = getStr(row, idx.accountType);
                    const primaryAddr = getStr(row, idx.primaryAddr);
                    const endorseRaw = row[idx.endorseDate];
                    const pulloutDate = calcPullout(endorseRaw);
                    const pulloutRaw = pulloutDate || row[idx.pulloutDate];
                    const endorseDisplay = formatToMMDDYYYY(endorseRaw);
                    const pulloutDisplay = pulloutDate ? formatUTC(pulloutDate) : formatToMMDDYYYY(pulloutRaw);
                    const dlType = getDlType(accountType);
                    const addType = 'primary address';

                    output.push({
                        'uniq': chCode + addType,
                        'ACCOUNT NUMBER': hlidNo,
                        'BANK': 'PIF HOME LOAN',
                        'PLACEMENT': branch,
                        'CH CODE': chCode,
                        'CH NAME': name,
                        'ADD TYPE': addType,
                        'ADDRESS': primaryAddr,
                        'AREA': '',
                        'MUNICIPALITY': priCity,
                        'BRGY': priBrgy,
                        'FINAL AREA': '',
                        'DL TYPE': dlType,
                        'REFERENCE CODE': reffCode,
                        'AUTOFIELD DATE': todayStr,
                        'OB/PRINCIPAL': outbal,
                        'AMOUNT DUE': amountDue,
                        'ENDO DATE': endorseDisplay,
                        'ACCOUNT TYPE': accountType,
                        'REMARKS': 'NEW ENDO',
                        'POUT DATE': pulloutDisplay,
                        '_endorseRaw': endorseRaw,
                        '_pulloutRaw': pulloutRaw,
                    });
                }

                // ---- SECONDARY rows ----
                for (const row of sourceRows) {
                    const chCode = getStr(row, idx.chCode);
                    const hlidNo = getStr(row, idx.hlidNo);
                    const name = getStr(row, idx.name);
                    const branch = getStr(row, idx.branch);
                    const secCity = getStr(row, idx.secCity);
                    const secBrgy = getStr(row, idx.secBrgy);
                    const reffCode = getStr(row, idx.reffCode);
                    const outbal = getNum(row, idx.outbal);
                    const amountDue = getNum(row, idx.amountDue);
                    const accountType = getStr(row, idx.accountType);
                    const secondaryAddr = getStr(row, idx.secondaryAddr);
                    const endorseRaw = row[idx.endorseDate];
                    const pulloutDate = calcPullout(endorseRaw);
                    const pulloutRaw = pulloutDate || row[idx.pulloutDate];
                    const endorseDisplay = formatToMMDDYYYY(endorseRaw);
                    const pulloutDisplay = pulloutDate ? formatUTC(pulloutDate) : formatToMMDDYYYY(pulloutRaw);
                    const dlType = getDlType(accountType);
                    const addType = 'secondary address';

                    output.push({
                        'uniq': chCode + addType,
                        'ACCOUNT NUMBER': hlidNo,
                        'BANK': 'PIF HOME LOAN',
                        'PLACEMENT': branch,
                        'CH CODE': chCode,
                        'CH NAME': name,
                        'ADD TYPE': addType,
                        'ADDRESS': secondaryAddr,
                        'AREA': '',
                        'MUNICIPALITY': secCity,
                        'BRGY': secBrgy,
                        'FINAL AREA': '',
                        'DL TYPE': dlType,
                        'REFERENCE CODE': reffCode,
                        'AUTOFIELD DATE': todayStr,
                        'OB/PRINCIPAL': outbal,
                        'AMOUNT DUE': amountDue,
                        'ENDO DATE': endorseDisplay,
                        'ACCOUNT TYPE': accountType,
                        'REMARKS': 'NEW ENDO',
                        'POUT DATE': pulloutDisplay,
                        '_endorseRaw': endorseRaw,
                        '_pulloutRaw': pulloutRaw,
                    });
                }

                return output;
            }

            // ----- Render preview (first 15 rows) -----
            function renderPreview(data) {
                if (!data || data.length === 0) {
                    previewArea.style.display = 'none';
                    return;
                }
                previewArea.style.display = 'block';

                const displayKeys = Object.keys(data[0]).filter(k => !k.startsWith('_'));
                previewHead.innerHTML = '<tr>' + displayKeys.map(h => `<th>${esc(h)}</th>`).join('') + '</tr>';

                const slice = data.slice(0, 15);
                previewBody.innerHTML = slice.map(row => {
                    return '<tr>' + displayKeys.map(h => {
                        let val = row[h];
                        if (typeof val === 'number' && val !== 0) val = val.toFixed(2);
                        else if (val === '' || val === null || val === undefined) val = '';
                        return `<td>${esc(val)}</td>`;
                    }).join('') + '</tr>';
                }).join('');

                statsEl.textContent = `${data.length} rows generated (${data.length / 2} source records)`;
                downloadBtn.disabled = false;
                resetBtn.disabled = false;
            }

            // ----- Download using ExcelJS – header row gets styling, data gets font size 9 -----
            function downloadSummary(data, originalFileName) {
                if (!data || data.length === 0) {
                    setStatus('No data to download.', 'error');
                    return;
                }

                if (typeof ExcelJS === 'undefined') {
                    setStatus('ExcelJS library not loaded. Cannot format Excel file.', 'error');
                    return;
                }

                try {
                    const workbook = new ExcelJS.Workbook();
                    // Sheet name changed to "SUMMARY"
                    const worksheet = workbook.addWorksheet('SUMMARY');

                    // Define columns with headers and widths
                    const columnDefs = [
                        { header: 'uniq', key: 'uniq', width: 25 },
                        { header: 'ACCOUNT NUMBER', key: 'ACCOUNT NUMBER', width: 18 },
                        { header: 'BANK', key: 'BANK', width: 15 },
                        { header: 'PLACEMENT', key: 'PLACEMENT', width: 15 },
                        { header: 'CH CODE', key: 'CH CODE', width: 15 },
                        { header: 'CH NAME', key: 'CH NAME', width: 25 },
                        { header: 'ADD TYPE', key: 'ADD TYPE', width: 18 },
                        { header: 'ADDRESS', key: 'ADDRESS', width: 40 },
                        { header: 'AREA', key: 'AREA', width: 15 },
                        { header: 'MUNICIPALITY', key: 'MUNICIPALITY', width: 20 },
                        { header: 'BRGY', key: 'BRGY', width: 20 },
                        { header: 'FINAL AREA', key: 'FINAL AREA', width: 20 },
                        { header: 'DL TYPE', key: 'DL TYPE', width: 10 },
                        { header: 'REFERENCE CODE', key: 'REFERENCE CODE', width: 15 },
                        { header: 'AUTOFIELD DATE', key: 'AUTOFIELD DATE', width: 15 },
                        { header: 'OB/PRINCIPAL', key: 'OB/PRINCIPAL', width: 18 },
                        { header: 'AMOUNT DUE', key: 'AMOUNT DUE', width: 18 },
                        { header: 'ENDO DATE', key: 'ENDO DATE', width: 15 },
                        { header: 'ACCOUNT TYPE', key: 'ACCOUNT TYPE', width: 18 },
                        { header: 'REMARKS', key: 'REMARKS', width: 15 },
                        { header: 'POUT DATE', key: 'POUT DATE', width: 15 },
                    ];

                    worksheet.columns = columnDefs;

                    // ----- Write header row (row 1) with styles -----
                    const headerRow = worksheet.getRow(1);
                    columnDefs.forEach((col, idx) => {
                        const cell = headerRow.getCell(idx + 1);
                        cell.value = col.header;
                        // Apply header style: font 9, bold, center, thin borders
                        cell.font = { size: 9, bold: true, name: 'Calibri' };
                        cell.alignment = { horizontal: 'center', vertical: 'middle' };
                        cell.border = {
                            top: { style: 'thin' },
                            left: { style: 'thin' },
                            bottom: { style: 'thin' },
                            right: { style: 'thin' },
                        };
                    });

                    // ----- Write data rows (font size 9, plain, but with number/date formats) -----
                    const dateColumns = ['AUTOFIELD DATE', 'ENDO DATE', 'POUT DATE'];
                    const numberColumns = ['OB/PRINCIPAL', 'AMOUNT DUE'];

                    data.forEach((row, rowIndex) => {
                        const excelRow = worksheet.getRow(rowIndex + 2);
                        columnDefs.forEach((col, colIndex) => {
                            const key = col.key;
                            const cell = excelRow.getCell(colIndex + 1);
                            let value = row[key];

                            // Handle date columns
                            if (dateColumns.includes(key)) {
                                if (key === 'AUTOFIELD DATE') {
                                    // today's calendar date at UTC midnight, so Excel shows today (not yesterday) in any timezone
                                    const now = new Date();
                                    const d = new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()));
                                    cell.value = d;
                                    cell.numFmt = 'mm/dd/yyyy';
                                } else {
                                    let rawKey = (key === 'ENDO DATE') ? '_endorseRaw' : '_pulloutRaw';
                                    let rawVal = row[rawKey];
                                    let dateObj = parseDateValue(rawVal);
                                    if (dateObj) {
                                        cell.value = dateObj;
                                        cell.numFmt = 'mm/dd/yyyy';
                                    } else {
                                        let fallback = parseDateValue(row[key]);
                                        if (fallback) {
                                            cell.value = fallback;
                                            cell.numFmt = 'mm/dd/yyyy';
                                        } else {
                                            cell.value = row[key] || '';
                                        }
                                    }
                                }
                            }
                            // Handle number columns
                            else if (numberColumns.includes(key)) {
                                if (typeof value === 'number' && !isNaN(value)) {
                                    cell.value = value;
                                    cell.numFmt = '#,##0.00';
                                } else {
                                    cell.value = value || '';
                                }
                            }
                            // All other columns
                            else {
                                cell.value = value || '';
                            }

                            // Apply font size 9 to all data cells
                            cell.font = { size: 9, name: 'Calibri' };
                        });
                    });

                    // ----- Generate and download with custom file name -----
                    const todayStr = getTodayMMDDYYYYDash();
                    const fileName = `SUMMARY PIF HOMELOAN NEW ENDO ${todayStr}.xlsx`;

                    workbook.xlsx.writeBuffer().then(buffer => {
                        const blob = new Blob([buffer], {
                            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                        });
                        const link = document.createElement('a');
                        link.href = URL.createObjectURL(blob);
                        link.download = fileName;
                        document.body.appendChild(link);
                        link.click();
                        document.body.removeChild(link);
                        setTimeout(() => URL.revokeObjectURL(link.href), 1000);
                        setStatus(`File "${fileName}" downloaded successfully!`, 'success');
                    }).catch(err => {
                        console.error(err);
                        setStatus(`Error generating Excel: ${err.message}`, 'error');
                    });

                } catch (err) {
                    console.error(err);
                    setStatus(`Error: ${err.message}`, 'error');
                }
            }

            // ----- Process uploaded file -----
            function processFile(file) {
                if (!file) {
                    setStatus('No file selected.', 'error');
                    return;
                }

                const ext = file.name.split('.').pop().toLowerCase();
                if (ext !== 'xlsx' && ext !== 'xls') {
                    setStatus(`File "${file.name}" is not an Excel file (.xlsx or .xls).`, 'error');
                    return;
                }

                if (typeof XLSX === 'undefined') {
                    setStatus('SheetJS library not loaded. Please check your internet connection and refresh.', 'error');
                    return;
                }

                setStatus('Reading file...', 'info');

                const reader = new FileReader();
                reader.onload = function(e) {
                    try {
                        const data = new Uint8Array(e.target.result);
                        const workbook = XLSX.read(data, { type: 'array' });
                        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                        const json = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });

                        if (!json || json.length < 2) {
                            setStatus('File appears empty or has no data rows.', 'error');
                            return;
                        }

                        const headers = json[0];
                        const rows = json.slice(1);

                        const outputData = transformToSummary(rows, headers);
                        parsedData = outputData;
                        sourceFileName = file.name;

                        renderPreview(outputData);
                        setStatus(`Success! ${outputData.length} rows mapped.`, 'success');
                        downloadBtn.disabled = false;
                        resetBtn.disabled = false;

                    } catch (err) {
                        console.error(err);
                        setStatus(`Error: ${err.message}`, 'error');
                    }
                };
                reader.onerror = function() {
                    setStatus('Failed to read file.', 'error');
                };
                reader.readAsArrayBuffer(file);
            }

            // ----- Event Listeners -----

            dropZone.addEventListener('dragover', (e) => {
                e.preventDefault();
                dropZone.classList.add('dragover');
            });
            dropZone.addEventListener('dragleave', () => {
                dropZone.classList.remove('dragover');
            });
            dropZone.addEventListener('drop', (e) => {
                e.preventDefault();
                dropZone.classList.remove('dragover');
                const files = e.dataTransfer.files;
                if (files.length > 0) {
                    processFile(files[0]);
                }
            });

            fileInput.addEventListener('change', (e) => {
                const files = e.target.files;
                if (files.length > 0) {
                    processFile(files[0]);
                }
                fileInput.value = '';
            });

            downloadBtn.addEventListener('click', () => {
                if (parsedData.length > 0) {
                    downloadSummary(parsedData, sourceFileName);
                } else {
                    setStatus('No data to download. Please load a file first.', 'error');
                }
            });

            // Reset button handler
            resetBtn.addEventListener('click', resetAll);

            // Initial status
            setStatus('Drop your PIF Excel file here, or click to browse.', 'info');
            resetBtn.disabled = true;

            // Library checks
            if (typeof XLSX !== 'undefined') console.log('SheetJS loaded.');
            if (typeof ExcelJS !== 'undefined') console.log('ExcelJS loaded.');
        })();
    


  // Show the chosen file name in the Summary tool (its file input is hidden behind the drop zone).
  const smInput = document.getElementById("sm-fileInput");
  const smName = document.getElementById("sm-fileName");
  if (smInput && smName) smInput.addEventListener("change", () => {
    smName.textContent = smInput.files.length ? smInput.files[0].name : "";
  });
  const smReset = document.getElementById("sm-resetBtn");
  if (smReset && smName) smReset.addEventListener("click", () => { smName.textContent = ""; });
})();
