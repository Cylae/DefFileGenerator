    // =========================================================================
    // TAB 2: SunPM Tagger
    // =========================================================================
    const tagDropZone = document.getElementById('tagDropZone');
    const tagFileInput = document.getElementById('tagFileInput');
    const tagFileDetails = document.getElementById('tagFileDetails');
    const tagFileName = document.getElementById('tagFileName');
    const tagRemoveFileBtn = document.getElementById('tagRemoveFileBtn');
    const tagProcessBtn = document.getElementById('tagProcessBtn');
    const tagResultsSection = document.getElementById('tagResultsSection');
    const tagPreviewBody = document.getElementById('tagPreviewBody');
    const tagCountBadge = document.getElementById('tagCountBadge');
    const tagRegisterBadge = document.getElementById('tagRegisterBadge');
    const tagDownloadBtn = document.getElementById('tagDownloadBtn');
    const tagCopyBtn = document.getElementById('tagCopyBtn');
    const tagFilterInput = document.getElementById('tagFilterInput');
    const tagCategorySelect = document.getElementById('tagCategorySelect');
    const tagOverwriteCheck = document.getElementById('tagOverwriteCheck');

    const tagRequest = requestSlot();
    const auditRequest = requestSlot();
    const pillarsRequest = requestSlot();
    let tagSelectedFile = null;
    let taggedCsvContent = null;
    let taggedFilename = 'definition_tagged.csv';

    function resetTagRequests() {
        tagRequest.cancel();
        taggedCsvContent = null;
        tagProcessBtn.textContent = 'Apply Canonical SunPM Tags';
    }

    setupDropZone(tagDropZone, tagFileInput, (file) => {
        resetTagRequests();
        tagSelectedFile = file;
        tagFileName.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
        tagDropZone.classList.add('hidden');
        tagFileDetails.classList.remove('hidden');
        tagProcessBtn.disabled = false;
        tagResultsSection.classList.add('hidden');
        const errBox = document.getElementById('tagErrorBox');
        if (errBox) errBox.classList.add('hidden');
    });

    if (tagRemoveFileBtn && tagRemoveFileBtn.addEventListener) {
        tagRemoveFileBtn.addEventListener('click', () => {
            resetTagRequests();
            tagSelectedFile = null;
            if (tagFileInput) tagFileInput.value = '';
            tagDropZone.classList.remove('hidden');
            tagFileDetails.classList.add('hidden');
            tagProcessBtn.disabled = true;
            tagResultsSection.classList.add('hidden');
            const errBox = document.getElementById('tagErrorBox');
            if (errBox) errBox.classList.add('hidden');
            taggedCsvContent = null;
        });
    }

    if (tagProcessBtn && tagProcessBtn.addEventListener) {
        tagProcessBtn.addEventListener('click', async () => {
            if (!tagSelectedFile) return;

            const category = tagCategorySelect ? tagCategorySelect.value : '';
            const overwrite = tagOverwriteCheck ? tagOverwriteCheck.checked : false;

            const signal = tagRequest.start();
            const formData = new FormData();
            formData.append('file', tagSelectedFile);
            if (category) formData.append('category', category);
            formData.append('overwrite', overwrite ? 'true' : 'false');
            formData.append('normalize_legacy', 'true');

            const tagErrorBox = document.getElementById('tagErrorBox');
            const tagErrorMessage = document.getElementById('tagErrorMessage');
            if (tagErrorBox) tagErrorBox.classList.add('hidden');

            tagProcessBtn.disabled = true;
            tagProcessBtn.textContent = 'Tagging SunPM registers...';

            try {
                const response = await fetch('/api/tag', {
                    method: 'POST',
                    body: formData,
                    signal,
                });

                if (!response.ok) {
                    let errDetail = 'Error during tagging';
                    try {
                        const err = await response.json();
                        errDetail = errorDetailText(err.detail, errDetail);
                    } catch (_) {
                        errDetail = `HTTP Error ${response.status}: ${response.statusText}`;
                    }
                    if (signal.aborted) return;
                    showToast(errDetail, 'error');
                    if (tagErrorBox && tagErrorMessage) {
                        tagErrorMessage.textContent = errDetail;
                        tagErrorBox.classList.remove('hidden');
                    }
                    return;
                }

                const data = await response.json();
                if (signal.aborted) return;
                taggedCsvContent = data.csv_content;
                taggedFilename = data.filename;

                tagCountBadge.textContent = `${data.tags_updated ?? data.updated_count ?? 0} tags updated`;
                tagRegisterBadge.textContent = `${data.register_count ?? data.total_registers ?? 0} registers`;

                renderTagPreview(data.preview || []);
                tagResultsSection.classList.remove('hidden');
                showToast(`Tagging complete: ${data.tags_updated ?? 0} tags updated!`, 'success');
            } catch (err) {
                if (signal.aborted) return;
                const msg = `Network error: ${err.message}`;
                showToast(msg, 'error');
                if (tagErrorBox && tagErrorMessage) {
                    tagErrorMessage.textContent = msg;
                    tagErrorBox.classList.remove('hidden');
                }
            } finally {
                if (!signal.aborted) tagProcessBtn.disabled = false;
                if (!signal.aborted) tagProcessBtn.textContent = 'Apply Canonical SunPM Tags';
            }
        });
    }

    function renderTagPreview(rows) {
        if (!tagPreviewBody) return;
        tagPreviewBody.innerHTML = '';
        rows.forEach(r => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${escapeHtml(r.Name || '')}</td>
                <td><code>${escapeHtml(r.Tag || '')}</code></td>
                <td><code>${escapeHtml(r.Address ?? '')}</code></td>
                <td>${escapeHtml(r.Type || '')}</td>
                <td>${escapeHtml(r.Unit || '')}</td>
                <td>${escapeHtml(r.Action ?? '4')}</td>
            `;
            tagPreviewBody.appendChild(tr);
        });
    }

    if (tagDownloadBtn && tagDownloadBtn.addEventListener) {
        tagDownloadBtn.addEventListener('click', () => {
            if (!taggedCsvContent) return;
            triggerDownload(taggedCsvContent, taggedFilename);
        });
    }

    if (tagCopyBtn && tagCopyBtn.addEventListener) {
        tagCopyBtn.addEventListener('click', () => {
            if (!taggedCsvContent) return;
            copyToClipboard(taggedCsvContent, 'Tagged definition copied!');
        });
    }
    setupTableFilter(tagFilterInput, tagPreviewBody);

    // =========================================================================
    // TAB 3: Validator & Auditor (5 Apollo Pillars)
    // =========================================================================
    const auditDropZone = document.getElementById('auditDropZone');
    const auditFileInput = document.getElementById('auditFileInput');
    const auditFileDetails = document.getElementById('auditFileDetails');
    const auditFileName = document.getElementById('auditFileName');
    const auditRemoveFileBtn = document.getElementById('auditRemoveFileBtn');
    const auditProcessBtn = document.getElementById('auditProcessBtn');
    const auditPillarsBtn = document.getElementById('auditPillarsBtn');
    const auditResultsSection = document.getElementById('auditResultsSection');
    const pillarsResultsSection = document.getElementById('pillarsResultsSection');
    const pillarsGrid = document.getElementById('pillarsGrid');
    const pillarsIssuesList = document.getElementById('pillarsIssuesList');
    const pillarsStatusBadge = document.getElementById('pillarsStatusBadge');
    const auditStatusBadge = document.getElementById('auditStatusBadge');
    const auditRegistersBadge = document.getElementById('auditRegistersBadge');
    const auditErrorsBadge = document.getElementById('auditErrorsBadge');
    const auditWarningsBadge = document.getElementById('auditWarningsBadge');
    const auditIssuesList = document.getElementById('auditIssuesList');
    const auditDownloadFixedBtn = document.getElementById('auditDownloadFixedBtn');
    const auditCopyFixedBtn = document.getElementById('auditCopyFixedBtn');
    const auditStrictOverlapCheck = document.getElementById('auditStrictOverlapCheck');
    const auditAutoFixCheck = document.getElementById('auditAutoFixCheck');
    const auditErrorBox = document.getElementById('auditErrorBox');
    const auditErrorMessage = document.getElementById('auditErrorMessage');

    let auditSelectedFile = null;
    let auditFixedCsvContent = null;
    let auditFixedFilename = 'definition_repaired.csv';

    function resetAuditRequests() {
        auditRequest.cancel();
        pillarsRequest.cancel();
        auditFixedCsvContent = null;
        auditProcessBtn.textContent = 'Run Syntax & Overlap Audit';
        if (auditPillarsBtn) auditPillarsBtn.textContent = 'Verify Apollo 5 Pillars';
    }

    setupDropZone(auditDropZone, auditFileInput, (file) => {
        resetAuditRequests();
        auditSelectedFile = file;
        auditFileName.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
        auditDropZone.classList.add('hidden');
        auditFileDetails.classList.remove('hidden');
        auditProcessBtn.disabled = false;
        if (auditPillarsBtn) auditPillarsBtn.disabled = false;
        if (auditResultsSection) auditResultsSection.classList.add('hidden');
        if (pillarsResultsSection) pillarsResultsSection.classList.add('hidden');
        if (auditErrorBox) auditErrorBox.classList.add('hidden');
    });

    if (auditRemoveFileBtn && auditRemoveFileBtn.addEventListener) {
        auditRemoveFileBtn.addEventListener('click', () => {
            resetAuditRequests();
            auditSelectedFile = null;
            if (auditFileInput) auditFileInput.value = '';
            auditDropZone.classList.remove('hidden');
            auditFileDetails.classList.add('hidden');
            auditProcessBtn.disabled = true;
            if (auditPillarsBtn) auditPillarsBtn.disabled = true;
            if (auditResultsSection) auditResultsSection.classList.add('hidden');
            if (pillarsResultsSection) pillarsResultsSection.classList.add('hidden');
            if (auditErrorBox) auditErrorBox.classList.add('hidden');
            auditFixedCsvContent = null;
        });
    }

    // 5 PILLARS CHECK HANDLER
    if (auditPillarsBtn && auditPillarsBtn.addEventListener) {
        auditPillarsBtn.addEventListener('click', async () => {
            if (!auditSelectedFile) return;

            const signal = pillarsRequest.start();
            const formData = new FormData();
            formData.append('file', auditSelectedFile);

            if (auditErrorBox) auditErrorBox.classList.add('hidden');
            auditPillarsBtn.disabled = true;
            auditPillarsBtn.textContent = 'Verifying 5 Pillars...';

            try {
                const response = await fetch('/api/pillars', {
                    method: 'POST',
                    body: formData,
                    signal,
                });

                if (!response.ok) {
                    let errDetail = 'Error verifying 5 Pillars';
                    try {
                        const err = await response.json();
                        errDetail = errorDetailText(err.detail, errDetail);
                    } catch (_) {
                        errDetail = `HTTP Error ${response.status}: ${response.statusText}`;
                    }
                    if (signal.aborted) return;
                    showToast(errDetail, 'error');
                    if (auditErrorBox && auditErrorMessage) {
                        auditErrorMessage.textContent = errDetail;
                        auditErrorBox.classList.remove('hidden');
                    }
                    return;
                }

                const data = await response.json();
                if (signal.aborted) return;
                renderPillarsReport(data);
                if (pillarsResultsSection) pillarsResultsSection.classList.remove('hidden');
            } catch (err) {
                if (signal.aborted) return;
                const msg = `Network error: ${err.message}`;
                showToast(msg, 'error');
                if (auditErrorBox && auditErrorMessage) {
                    auditErrorMessage.textContent = msg;
                    auditErrorBox.classList.remove('hidden');
                }
            } finally {
                if (!signal.aborted) auditPillarsBtn.disabled = false;
                if (!signal.aborted) auditPillarsBtn.textContent = 'Verify Apollo 5 Pillars';
            }
        });
    }

    function renderPillarsReport(data) {
        if (!pillarsGrid) return;
        pillarsGrid.innerHTML = '';

        const pillarsMeta = [
            { id: 'naming', title: '1. Standard Naming', desc: '<PREFIX>_<Manufacturer>_<Model>.csv' },
            { id: 'addressing', title: '2. Modbus Addressing', desc: 'Exact decimal 0..65535, STRING suffixes' },
            { id: 'function_codes', title: '3. Function Codes', desc: 'Modbus function codes 1, 2, 3, 4' },
            { id: 'action_codes', title: '4. Action Codes', desc: 'Webdyn action codes 0, 1, 2, 4, 8, 9, 10' },
            { id: 'tags', title: '5. Canonical Tags', desc: 'SunPM tags without physical duplicates' },
            { id: 'encoding_schema', title: '6. Schema & UTF-8', desc: 'Strict UTF-8 without BOM, 11 columns' },
        ];

        pillarsMeta.forEach(p => {
            const pass = data.pillars?.[p.id] === true;
            const card = document.createElement('div');
            card.className = `pillar-card ${pass ? 'pass' : 'fail'}`;
            card.innerHTML = `
                <div class="pillar-title">${escapeHtml(p.title)}</div>
                <div class="pillar-desc">${escapeHtml(p.desc)}</div>
                <span class="pillar-badge">${pass ? '✓ COMPLIANT' : '✗ NON-COMPLIANT'}</span>
            `;
            pillarsGrid.appendChild(card);
        });

        if (pillarsStatusBadge) {
            pillarsStatusBadge.textContent = data.is_valid ? '100% 5-Pillar Compliant (PASS)' : 'Non-Compliant (Failures detected)';
            pillarsStatusBadge.className = `badge ${data.is_valid ? 'badge-success' : 'badge-error'}`;
        }

        if (pillarsIssuesList) {
            pillarsIssuesList.innerHTML = '';
            if (data.issues && data.issues.length) {
                data.issues.forEach(iss => {
                    const div = document.createElement('div');
                    div.className = 'audit-issue-card error';
                    div.innerHTML = `<span class="issue-level">PILLAR</span> <span>${escapeHtml(iss)}</span>`;
                    pillarsIssuesList.appendChild(div);
                });
            } else {
                const div = document.createElement('div');
                div.className = 'audit-issue-card info';
                div.innerHTML = `<span class="issue-level">INFO</span> <span>All Apollo 5-Pillar rules are strictly satisfied.</span>`;
                pillarsIssuesList.appendChild(div);
            }
        }
    }

    // AUDIT & OVERLAP PROCESS HANDLER
    if (auditProcessBtn && auditProcessBtn.addEventListener) {
        auditProcessBtn.addEventListener('click', async () => {
            if (!auditSelectedFile) return;

            const strictOverlap = auditStrictOverlapCheck ? auditStrictOverlapCheck.checked : true;
            const autoFix = auditAutoFixCheck ? auditAutoFixCheck.checked : false;

            const signal = auditRequest.start();
            const formData = new FormData();
            formData.append('file', auditSelectedFile);
            formData.append('strict_overlap', strictOverlap ? 'true' : 'false');
            formData.append('auto_fix', autoFix ? 'true' : 'false');

            if (auditErrorBox) auditErrorBox.classList.add('hidden');
            auditProcessBtn.disabled = true;
            auditProcessBtn.textContent = 'Auditing in progress...';

            try {
                const response = await fetch('/api/audit', {
                    method: 'POST',
                    body: formData,
                    signal,
                });

                if (!response.ok) {
                    let errDetail = 'Error during audit';
                    try {
                        const err = await response.json();
                        errDetail = errorDetailText(err.detail, errDetail);
                    } catch (_) {
                        errDetail = `HTTP Error ${response.status}: ${response.statusText}`;
                    }
                    if (signal.aborted) return;
                    showToast(errDetail, 'error');
                    if (auditErrorBox && auditErrorMessage) {
                        auditErrorMessage.textContent = errDetail;
                        auditErrorBox.classList.remove('hidden');
                    }
                    return;
                }

                const data = await response.json();
                if (signal.aborted) return;
                auditStatusBadge.textContent = data.valid ? 'Valid' : 'Issues Found';
                auditStatusBadge.className = `badge ${data.valid ? 'badge-success' : 'badge-error'}`;
                auditRegistersBadge.textContent = `${data.register_count || 0} registers`;

                if (data.error_count > 0) {
                    auditErrorsBadge.textContent = `${data.error_count} errors`;
                    auditErrorsBadge.classList.remove('hidden');
                } else {
                    auditErrorsBadge.classList.add('hidden');
                }

                if (data.warning_count > 0) {
                    auditWarningsBadge.textContent = `${data.warning_count} warnings`;
                    auditWarningsBadge.classList.remove('hidden');
                } else {
                    auditWarningsBadge.classList.add('hidden');
                }

                auditIssuesList.innerHTML = '';
                const issues = data.issues || [];
                if (issues.length === 0) {
                    auditIssuesList.innerHTML = `<div class="audit-issue-card info"><span class="issue-level">INFO</span><span>No syntax issues or address collisions detected.</span></div>`;
                } else {
                    issues.forEach(iss => {
                        const level = iss.level || 'info';
                        const card = document.createElement('div');
                        const safeClassLevel = String(level).replace(/[^a-zA-Z0-9_-]/g, '');
                        card.className = `audit-issue-card ${safeClassLevel}`;
                        const lineText = iss.line ? `Line ${iss.line}: ` : '';
                        card.innerHTML = `<span class="issue-level">${escapeHtml(level)}</span> <span><strong>${escapeHtml(lineText)}</strong>${escapeHtml(iss.message || '')}</span>`;
                        auditIssuesList.appendChild(card);
                    });
                }

                if (data.fixed_csv_content) {
                    auditFixedCsvContent = data.fixed_csv_content;
                    auditFixedFilename = data.filename ? `repaired_${data.filename}` : 'definition_repaired.csv';
                    if (auditDownloadFixedBtn) auditDownloadFixedBtn.classList.remove('hidden');
                    if (auditCopyFixedBtn) auditCopyFixedBtn.classList.remove('hidden');
                } else {
                    auditFixedCsvContent = null;
                    if (auditDownloadFixedBtn) auditDownloadFixedBtn.classList.add('hidden');
                    if (auditCopyFixedBtn) auditCopyFixedBtn.classList.add('hidden');
                }

                if (auditResultsSection) auditResultsSection.classList.remove('hidden');
            } catch (err) {
                if (signal.aborted) return;
                const msg = `Server error: ${err.message}`;
                showToast(msg, 'error');
                if (auditErrorBox && auditErrorMessage) {
                    auditErrorMessage.textContent = msg;
                    auditErrorBox.classList.remove('hidden');
                }
            } finally {
                if (!signal.aborted) auditProcessBtn.disabled = false;
                if (!signal.aborted) auditProcessBtn.textContent = 'Run Syntax & Overlap Audit';
            }
        });
    }

    if (auditDownloadFixedBtn && auditDownloadFixedBtn.addEventListener) {
        auditDownloadFixedBtn.addEventListener('click', () => {
            if (!auditFixedCsvContent) return;
            triggerDownload(auditFixedCsvContent, auditFixedFilename);
        });
    }

    if (auditCopyFixedBtn && auditCopyFixedBtn.addEventListener) {
        auditCopyFixedBtn.addEventListener('click', () => {
            if (!auditFixedCsvContent) return;
            copyToClipboard(auditFixedCsvContent, 'Repaired definition copied!');
        });
    }

