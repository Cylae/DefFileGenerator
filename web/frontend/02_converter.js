    // =========================================================================
    // TAB 1: Convert Datasheet & Batch Multi-File Compiler
    // =========================================================================
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileDetails = document.getElementById('fileDetails');
    const fileName = document.getElementById('fileName');
    const removeFileBtn = document.getElementById('removeFileBtn');
    const convertBtn = document.getElementById('convertBtn');
    const convertLabel = convertBtn?.innerHTML;
    const resultsSection = document.getElementById('resultsSection');
    const previewBody = document.getElementById('previewBody');
    const registerBadge = document.getElementById('registerBadge');
    const validBadge = document.getElementById('validBadge');
    const downloadBtn = document.getElementById('downloadBtn');
    const downloadIniBtn = document.getElementById('downloadIniBtn');
    const qualityScoreBadge = document.getElementById('qualityScoreBadge');
    const loopbackBadge = document.getElementById('loopbackBadge');
    const copyBtn = document.getElementById('copyBtn');
    const previewFilterInput = document.getElementById('previewFilterInput');
    const convertScorecardPanel = document.getElementById('convertScorecardPanel');
    const convertPackingPanel = document.getElementById('convertPackingPanel');
    const convertExportedPanel = document.getElementById('convertExportedPanel');

    let selectedFile = null;
    let convertedCsvContent = null;
    let convertedFilename = 'definition.csv';
    let convertedIniContent = null;
    let convertedIniFilename = 'definition.ini';
    let requestVersion = 0;
    let pendingController = null;

    function resetResults() {
        resultsSection.classList.add('hidden');
        downloadBtn.disabled = true;
        if (downloadIniBtn) {
            downloadIniBtn.disabled = true;
            downloadIniBtn.classList.add('hidden');
        }
        if (qualityScoreBadge) qualityScoreBadge.classList.add('hidden');
        if (loopbackBadge) loopbackBadge.classList.add('hidden');
        if (convertScorecardPanel) {
            convertScorecardPanel.classList?.add('hidden');
            convertScorecardPanel.innerHTML = '';
        }
        if (convertPackingPanel) {
            convertPackingPanel.classList?.add('hidden');
            convertPackingPanel.innerHTML = '';
        }
        if (convertExportedPanel) {
            convertExportedPanel.classList?.add('hidden');
            convertExportedPanel.innerHTML = '';
        }
        if (copyBtn) copyBtn.disabled = true;
        if (previewFilterInput) previewFilterInput.value = '';
        const switcher = document.getElementById('convertFileSwitcher');
        if (switcher) switcher.classList.add('hidden');
        convertedCsvContent = null;
        convertedIniContent = null;
        const errBox = document.getElementById('convertErrorBox');
        if (errBox) errBox.classList.add('hidden');
    }

    function invalidateConversion() {
        requestVersion++;
        if (pendingController) {
            pendingController.abort();
            pendingController = null;
            convertBtn.disabled = !selectedFile;
            convertBtn.innerHTML = convertLabel;
        }
        resetResults();
    }

    const convertForm = document.getElementById('convertForm');
    if (convertForm && convertForm.addEventListener) {
        convertForm.addEventListener('input', invalidateConversion);
        convertForm.addEventListener('change', invalidateConversion);
    }

    setupDropZone(dropZone, fileInput, (file) => {
        selectedFile = file;
        invalidateConversion();
        fileName.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
        dropZone.classList.add('hidden');
        fileDetails.classList.remove('hidden');
        convertBtn.disabled = false;
        resultsSection.classList.add('hidden');
    });

    if (removeFileBtn && removeFileBtn.addEventListener) {
        removeFileBtn.addEventListener('click', () => {
            selectedFile = null;
            invalidateConversion();
            if (fileInput) fileInput.value = '';
            dropZone.classList.remove('hidden');
            fileDetails.classList.add('hidden');
            convertBtn.disabled = true;
        });
    }

    if (convertBtn && convertBtn.addEventListener) {
        convertBtn.addEventListener('click', async () => {
            if (!selectedFile) return;

            if (convertForm?.reportValidity && !convertForm.reportValidity()) return;
            const mfg = (document.getElementById('mfgInput').value || '').trim() || 'Manufacturer';
            const model = (document.getElementById('modelInput').value || '').trim() || 'Model';
            const protocol = document.getElementById('protocolSelect').value || 'Modbus';
            const category = document.getElementById('categorySelect').value || 'Inverter';
            const offset = document.getElementById('offsetInput').value || '0';
            const forcedWrite = (document.getElementById('forcedWriteInput').value || '').trim();
            const autoTagCheck = document.getElementById('autoTagCheck');
            const doTag = autoTagCheck ? autoTagCheck.checked : true;
            const sunspecMode = document.getElementById('sunspecModeSelect') ? document.getElementById('sunspecModeSelect').value : 'auto';
            const sunspecBase = document.getElementById('sunspecBaseSelect') ? document.getElementById('sunspecBaseSelect').value : '40000';
            const sunspecPorts = document.getElementById('sunspecPortsInput') ? document.getElementById('sunspecPortsInput').value : '0';
            const addressConventionEl = document.getElementById('addressConventionSelect');
            const byteOrderEl = document.getElementById('byteOrderSelect');
            const dedupPolicyEl = document.getElementById('deduplicatePolicySelect');
            const sortRegsEl = document.getElementById('sortRegistersCheck');
            const canonUnitsEl = document.getElementById('canonicalizeUnitsCheck');
            const extractUnitsEl = document.getElementById('extractUnitsCheck');
            const emitIniEl = document.getElementById('emitIniCheck');
            const verifyLoopbackEl = document.getElementById('verifyLoopbackCheck');
            const enableOcrEl = document.getElementById('enableOcrCheck');
            const exportTargetsEl = document.getElementById('exportTargetsSelect');

            const convertErrorBox = document.getElementById('convertErrorBox');
            const convertErrorMessage = document.getElementById('convertErrorMessage');
            if (convertErrorBox) convertErrorBox.classList.add('hidden');

            const formData = new FormData();
            formData.append('file', selectedFile);
            formData.append('manufacturer', mfg);
            formData.append('model', model);
            formData.append('protocol', protocol);
            formData.append('category', category);
            formData.append('address_offset', offset);
            formData.append('tag', doTag ? 'true' : 'false');
            formData.append('sunspec_mode', sunspecMode);
            formData.append('sunspec_base', sunspecBase);
            formData.append('sunspec_ports', sunspecPorts);
            if (forcedWrite) formData.append('forced_write', forcedWrite);
            if (addressConventionEl) formData.append('address_convention', addressConventionEl.value);
            if (byteOrderEl && byteOrderEl.value) formData.append('byte_order', byteOrderEl.value);
            if (dedupPolicyEl) formData.append('deduplicate_policy', dedupPolicyEl.value);
            if (sortRegsEl) formData.append('sort_registers', sortRegsEl.checked ? 'true' : 'false');
            if (canonUnitsEl) formData.append('canonicalize_units', canonUnitsEl.checked ? 'true' : 'false');
            if (extractUnitsEl) formData.append('extract_units_from_name', extractUnitsEl.checked ? 'true' : 'false');
            if (emitIniEl) formData.append('emit_classic_ini', emitIniEl.checked ? 'true' : 'false');
            if (verifyLoopbackEl) formData.append('verify_loopback', verifyLoopbackEl.checked ? 'true' : 'false');
            if (enableOcrEl && enableOcrEl.checked) formData.append('enable_ocr', 'true');
            if (exportTargetsEl && exportTargetsEl.value) formData.append('export_targets', exportTargetsEl.value);

            resetResults();
            convertBtn.disabled = true;
            convertBtn.textContent = 'Extracting & Converting...';

            if (pendingController) pendingController.abort();
            pendingController = new AbortController();
            const version = ++requestVersion;

            try {
                const response = await fetch('/api/convert', {
                    method: 'POST',
                    body: formData,
                    signal: pendingController.signal
                });

                if (version !== requestVersion) return;

                if (!response.ok) {
                    let errorDetail = 'Error during conversion';
                    try {
                        const err = await response.json();
                        errorDetail = errorDetailText(err.detail, errorDetail);
                    } catch (_) {
                        errorDetail = `HTTP ${response.status} Error: ${response.statusText}`;
                    }
                    if (version !== requestVersion) return;
                    showToast(errorDetail, 'error');
                    if (convertErrorBox && convertErrorMessage) {
                        convertErrorMessage.textContent = errorDetail;
                        convertErrorBox.classList.remove('hidden');
                    }
                    resultsSection.classList.add('hidden');
                    downloadBtn.disabled = true;
                    if (copyBtn) copyBtn.disabled = true;
                    return;
                }

                const data = await response.json();
                if (version !== requestVersion) return;
                convertedCsvContent = data.csv_content;
                convertedFilename = data.filename;

                const skipped = Math.max(0, (data.extracted_count || data.register_count) - data.register_count);
                registerBadge.textContent = `${data.register_count} registers generated${skipped ? ` (${skipped} skipped)` : ''}`;
                validBadge.textContent = data.is_valid === true ? 'Valid' : 'Invalid';
                validBadge.classList.toggle('badge-success', data.is_valid === true);
                validBadge.classList.toggle('badge-error', data.is_valid !== true);
                downloadBtn.disabled = data.is_valid !== true;
                if (copyBtn) copyBtn.disabled = data.is_valid !== true;
                if (qualityScoreBadge && data.scorecard) {
                    qualityScoreBadge.textContent = `Grade ${data.scorecard.grade} (${data.scorecard.score}/100)`;
                    qualityScoreBadge.classList.remove('hidden');
                    qualityScoreBadge.classList.toggle('badge-success', data.scorecard.score >= 75);
                    qualityScoreBadge.classList.toggle('badge-error', data.scorecard.score < 75);
                }
                if (convertScorecardPanel && data.scorecard) {
                    renderScorecardBar(convertScorecardPanel, data.scorecard);
                }
                if (loopbackBadge && data.loopback) {
                    const ok = data.loopback.passed === true;
                    loopbackBadge.textContent = ok
                        ? `Loopback PASS (${data.loopback.csv_signals_verified})`
                        : 'Loopback FAIL';
                    loopbackBadge.classList.remove('hidden');
                    loopbackBadge.classList.toggle('badge-success', ok);
                    loopbackBadge.classList.toggle('badge-error', !ok);
                }
                if (downloadIniBtn && data.ini_content) {
                    convertedIniContent = data.ini_content;
                    convertedIniFilename = data.ini_filename || 'definition.ini';
                    downloadIniBtn.disabled = data.is_valid !== true;
                    downloadIniBtn.classList.remove('hidden');
                }
                if (convertPackingPanel && data.packing_breakdown) {
                    convertPackingPanel.classList.remove('hidden');
                    renderPackingVisualizer(convertPackingPanel, data.packing_breakdown);
                }
                if (convertExportedPanel && data.exported_targets && Object.keys(data.exported_targets).length > 0) {
                    renderExportedTargets(convertExportedPanel, data.exported_targets);
                }
                renderConvertPreview(data.preview || []);
                resultsSection.classList.remove('hidden');

                // Multi-profile handling (Native + SunSpec files)
                const currentFiles = [{
                    filename: data.filename,
                    csv_content: data.csv_content,
                    preview: data.preview,
                    register_count: data.register_count,
                    is_valid: data.is_valid === true,
                    has_native_extras: true,
                    label: 'Modbus Native'
                }];
                if (data.sunspec_files && data.sunspec_files.length) {
                    data.sunspec_files.forEach(sf => {
                        currentFiles.push({
                            filename: sf.filename,
                            csv_content: sf.csv_content,
                            preview: sf.preview,
                            register_count: sf.register_count,
                            is_valid: sf.is_valid !== false,
                            has_native_extras: false,
                            label: `SunSpec ${sf.profile} (${sf.topology})`
                        });
                    });
                }
                const switcher = document.getElementById('convertFileSwitcher');
                const pillsContainer = document.getElementById('convertProfilePills');
                if (switcher && pillsContainer) {
                    if (currentFiles.length > 1) {
                        switcher.classList.remove('hidden');
                        pillsContainer.innerHTML = '';
                        currentFiles.forEach((fileObj, idx) => {
                            const btn = document.createElement('button');
                            btn.className = `pill-btn ${idx === 0 ? 'active' : ''}`;
                            btn.textContent = `${fileObj.label} (${fileObj.register_count})`;
                            btn.addEventListener('click', () => {
                                if (version !== requestVersion) return;
                                pillsContainer.querySelectorAll('.pill-btn').forEach(b => b.classList.remove('active'));
                                btn.classList.add('active');
                                convertedCsvContent = fileObj.csv_content;
                                convertedFilename = fileObj.filename;
                                registerBadge.textContent = `${fileObj.register_count} registers`;
                                validBadge.textContent = fileObj.is_valid ? 'Valid' : 'Invalid';
                                validBadge.classList.toggle('badge-success', fileObj.is_valid);
                                validBadge.classList.toggle('badge-error', !fileObj.is_valid);
                                downloadBtn.disabled = !fileObj.is_valid;
                                if (copyBtn) copyBtn.disabled = !fileObj.is_valid;
                                if (downloadIniBtn) {
                                    downloadIniBtn.classList.toggle('hidden', !(fileObj.has_native_extras && convertedIniContent));
                                    downloadIniBtn.disabled = !(fileObj.has_native_extras && fileObj.is_valid && convertedIniContent);
                                }
                                if (qualityScoreBadge) qualityScoreBadge.classList.toggle('hidden', !(fileObj.has_native_extras && data.scorecard));
                                if (loopbackBadge) loopbackBadge.classList.toggle('hidden', !(fileObj.has_native_extras && data.loopback));
                                if (convertScorecardPanel) convertScorecardPanel.classList.toggle('hidden', !(fileObj.has_native_extras && data.scorecard));
                                if (convertPackingPanel) convertPackingPanel.classList.toggle('hidden', !(fileObj.has_native_extras && data.packing_breakdown));
                                renderConvertPreview(fileObj.preview || []);
                            });
                            pillsContainer.appendChild(btn);
                        });
                        showToast(`Generated ${currentFiles.length} profiles (Native + SunSpec)`, 'info');
                    } else {
                        switcher.classList.add('hidden');
                    }
                }

            } catch (err) {
                if (version === requestVersion && err.name !== 'AbortError') {
                    const msg = `Network or server error: ${err.message}`;
                    showToast(msg, 'error');
                    if (convertErrorBox && convertErrorMessage) {
                        convertErrorMessage.textContent = msg;
                        convertErrorBox.classList.remove('hidden');
                    }
                }
            } finally {
                if (version === requestVersion) {
                    pendingController = null;
                    convertBtn.disabled = !selectedFile;
                    convertBtn.innerHTML = convertLabel;
                }
            }
        });
    }

    function renderExportedTargets(containerEl, exportedTargets) {
        if (!containerEl) return;
        containerEl.innerHTML = '';
        const entries = Object.entries(exportedTargets || {});
        if (entries.length === 0) {
            containerEl.classList.add('hidden');
            return;
        }
        containerEl.classList.remove('hidden');
        const heading = document.createElement('div');
        heading.style.fontSize = '0.85rem';
        heading.style.fontWeight = '600';
        heading.style.marginBottom = '6px';
        heading.textContent = 'Exported Multi-Target Artifacts:';
        containerEl.appendChild(heading);

        const row = document.createElement('div');
        row.style.display = 'flex';
        row.style.flexWrap = 'wrap';
        row.style.gap = '8px';
        entries.forEach(([targetName, artifacts]) => {
            (artifacts || []).forEach(art => {
                if (!art.is_binary && typeof art.content === 'string') {
                    const btn = document.createElement('button');
                    btn.type = 'button';
                    btn.className = 'btn btn-secondary btn-sm';
                    btn.textContent = `⬇ ${targetName}: ${art.filename}`;
                    btn.addEventListener('click', () => {
                        triggerDownload(art.content, art.filename, art.media_type || 'text/plain;charset=utf-8;');
                    });
                    row.appendChild(btn);
                }
            });
        });
        containerEl.appendChild(row);
    }

    function renderConvertPreview(rows) {
        if (!previewBody) return;
        previewBody.innerHTML = '';
        rows.forEach(r => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${escapeHtml(r.Name || '')}</td>
                <td><code>${escapeHtml(r.Tag || '')}</code></td>
                <td>${escapeHtml(r.RegisterType || 'Holding Register')}</td>
                <td><code>${escapeHtml(r.Address ?? '')}</code></td>
                <td>${escapeHtml(r.Type || '')}</td>
                <td>${escapeHtml(r.Factor ?? '1')}</td>
                <td>${escapeHtml(r.Offset ?? '0')}</td>
                <td>${escapeHtml(r.Unit || '')}</td>
                <td>${escapeHtml(r.Action ?? '4')}</td>
            `;
            previewBody.appendChild(tr);
        });
    }

    if (downloadBtn && downloadBtn.addEventListener) {
        downloadBtn.addEventListener('click', () => {
            if (!convertedCsvContent || downloadBtn.disabled) return;
            triggerDownload(convertedCsvContent, convertedFilename);
        });
    }

    if (downloadIniBtn && downloadIniBtn.addEventListener) {
        downloadIniBtn.addEventListener('click', () => {
            if (!convertedIniContent || downloadIniBtn.disabled) return;
            triggerDownload(convertedIniContent, convertedIniFilename, 'text/plain;charset=utf-8;');
        });
    }

    if (copyBtn && copyBtn.addEventListener) {
        copyBtn.addEventListener('click', () => {
            if (!convertedCsvContent || copyBtn.disabled) return;
            copyToClipboard(convertedCsvContent, 'Definition CSV copied to clipboard!');
        });
    }
    setupTableFilter(previewFilterInput, previewBody);

    // =========================================================================
    // Batch Multi-File Compiler UI (/api/convert/batch)
    // =========================================================================
    const batchFileInput = document.getElementById('batchFileInput');
    const batchFileList = document.getElementById('batchFileList');
    const batchConvertBtn = document.getElementById('batchConvertBtn');
    const batchClearBtn = document.getElementById('batchClearBtn');
    const batchResultsSection = document.getElementById('batchResultsSection');
    const batchSummaryBadge = document.getElementById('batchSummaryBadge');
    const batchResultsBody = document.getElementById('batchResultsBody');
    const batchRequest = requestSlot();
    let batchSelectedFiles = [];

    function renderBatchSelection() {
        if (!batchFileList) return;
        if (batchSelectedFiles.length === 0) {
            batchFileList.textContent = 'No batch files selected.';
            if (batchConvertBtn) batchConvertBtn.disabled = true;
            return;
        }
        batchFileList.innerHTML = batchSelectedFiles
            .map(f => `<span class="badge badge-info">${escapeHtml(f.name)} (${(f.size / 1024).toFixed(1)} KB)</span>`)
            .join(' ');
        if (batchConvertBtn) batchConvertBtn.disabled = false;
    }

    if (batchFileInput && batchFileInput.addEventListener) {
        batchFileInput.addEventListener('change', (e) => {
            const list = Array.from((e && e.target && e.target.files) || []);
            batchSelectedFiles = list.slice(0, 20);
            batchResultsSection?.classList.add('hidden');
            renderBatchSelection();
        });
    }

    if (batchClearBtn && batchClearBtn.addEventListener) {
        batchClearBtn.addEventListener('click', () => {
            batchRequest.cancel();
            batchSelectedFiles = [];
            if (batchFileInput) batchFileInput.value = '';
            batchResultsSection?.classList.add('hidden');
            renderBatchSelection();
        });
    }

    if (batchConvertBtn && batchConvertBtn.addEventListener) {
        batchConvertBtn.addEventListener('click', async () => {
            if (batchSelectedFiles.length === 0) return;
            const signal = batchRequest.start();
            const formData = new FormData();
            batchSelectedFiles.forEach(file => formData.append('files', file));
            formData.append('manufacturer', (document.getElementById('mfgInput')?.value || '').trim() || 'Manufacturer');
            formData.append('category', document.getElementById('categorySelect')?.value || 'Inverter');
            formData.append('protocol', document.getElementById('protocolSelect')?.value || 'Modbus');
            formData.append('sunspec_mode', 'off');
            formData.append('emit_classic_ini', document.getElementById('emitIniCheck')?.checked ? 'true' : 'false');

            batchConvertBtn.disabled = true;
            batchConvertBtn.textContent = 'Compiling Batch...';
            try {
                const res = await fetch('/api/convert/batch', { method: 'POST', body: formData, signal });
                if (!res.ok) {
                    const errData = await res.json().catch(() => ({}));
                    throw new Error(errorDetailText(errData.detail, `HTTP ${res.status}`));
                }
                const data = await res.json();
                if (signal.aborted) return;
                if (batchSummaryBadge) {
                    batchSummaryBadge.textContent = `${data.succeeded}/${data.total_files} succeeded`;
                    batchSummaryBadge.className = `badge ${data.failed === 0 ? 'badge-success' : 'badge-warning'}`;
                }
                if (batchResultsBody) {
                    batchResultsBody.innerHTML = '';
                    (data.results || []).forEach(item => {
                        const tr = document.createElement('tr');
                        const scoreText = item.scorecard ? `${item.scorecard.grade} (${item.scorecard.score}/100)` : '-';
                        const statusHtml = item.success
                            ? `<span class="badge badge-success">OK (${escapeHtml(item.register_count)} regs)</span>`
                            : `<span class="badge badge-error">${escapeHtml(item.error || 'Failed')}</span>`;
                        tr.innerHTML = `
                            <td><code>${escapeHtml(item.filename)}</code></td>
                            <td>${statusHtml}</td>
                            <td>${escapeHtml(scoreText)}</td>
                            <td></td>
                        `;
                        const actionTd = tr.children[3];
                        if (item.success && item.csv_content && actionTd) {
                            const dlBtn = document.createElement('button');
                            dlBtn.type = 'button';
                            dlBtn.className = 'btn btn-primary btn-sm';
                            dlBtn.textContent = '⬇ CSV';
                            dlBtn.addEventListener('click', () => triggerDownload(item.csv_content, item.output_filename || `${item.filename}.csv`));
                            actionTd.appendChild(dlBtn);
                        }
                        batchResultsBody.appendChild(tr);
                    });
                }
                batchResultsSection?.classList.remove('hidden');
                showToast(`Batch finished: ${data.succeeded}/${data.total_files} compiled`, data.failed === 0 ? 'success' : 'warning');
            } catch (err) {
                if (!signal.aborted) showToast(`Batch error: ${err.message}`, 'error');
            } finally {
                if (!signal.aborted) {
                    batchConvertBtn.disabled = batchSelectedFiles.length === 0;
                    batchConvertBtn.textContent = t('batchRunBtn', 'Compile Batch');
                }
            }
        });
    }
