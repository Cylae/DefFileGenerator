    // =========================================================================
    // TAB: Autonomous Modbus Discovery (Phase B)
    // =========================================================================
    const discoveryQueryInput = document.getElementById('discoveryQueryInput');
    const discoveryTargetSelect = document.getElementById('discoveryTargetSelect');
    const discoveryRunBtn = document.getElementById('discoveryRunBtn');
    const discoveryEnableOcr = document.getElementById('discoveryEnableOcr');
    const discoveryManualFileInput = document.getElementById('discoveryManualFileInput');
    const discoveryStatusBox = document.getElementById('discoveryStatusBox');
    const discoveryStatusTitle = document.getElementById('discoveryStatusTitle');
    const discoveryStatusBadge = document.getElementById('discoveryStatusBadge');
    const discoveryStatusDetail = document.getElementById('discoveryStatusDetail');
    const discoveryResultsSection = document.getElementById('discoveryResultsSection');
    const discoveryRegistersBadge = document.getElementById('discoveryRegistersBadge');
    const discoveryPillarsBadge = document.getElementById('discoveryPillarsBadge');
    const discoveryCopyBtn = document.getElementById('discoveryCopyBtn');
    const discoveryDownloadBtn = document.getElementById('discoveryDownloadBtn');
    const discoveryEvidenceBtn = document.getElementById('discoveryEvidenceBtn');
    const discoveryDocMeta = document.getElementById('discoveryDocMeta');
    const discoveryPreviewBody = document.getElementById('discoveryPreviewBody');

    let currentDiscoveryCsv = '';
    let currentDiscoveryFilename = 'discovered_modbus_definition.csv';
    let currentDiscoveryEvidence = '';

    function updateDiscoveryStatus(title, badgeText, badgeClass, detailText) {
        if (!discoveryStatusBox) return;
        if (discoveryStatusBox.classList) discoveryStatusBox.classList.remove('hidden');
        if (discoveryStatusTitle) discoveryStatusTitle.textContent = title;
        if (discoveryStatusBadge) {
            discoveryStatusBadge.textContent = badgeText;
            discoveryStatusBadge.className = `badge ${badgeClass}`;
        }
        if (discoveryStatusDetail) discoveryStatusDetail.textContent = detailText;
    }

    function getDiscoveryRows(data) {
        if (!data) return [];
        if (Array.isArray(data.preview) && data.preview.length > 0) return data.preview;
        if (data.model && typeof data.model === 'object' && Array.isArray(data.model.registers)) {
            return data.model.registers;
        }
        return [];
    }

    function getDiscoveryRegisterCount(data) {
        if (!data) return 0;
        if (typeof data.register_count === 'number') return data.register_count;
        if (data.model && typeof data.model === 'object') {
            if (typeof data.model.total_registers === 'number') return data.model.total_registers;
            if (Array.isArray(data.model.registers)) return data.model.registers.length;
        }
        if (Array.isArray(data.preview)) return data.preview.length;
        return 0;
    }

    function renderDiscoveryResult(data) {
        if (!data) return;
        currentDiscoveryCsv = data.csv_content || '';
        currentDiscoveryEvidence = data.evidence_report || '';

        const modelObj = (data.model && typeof data.model === 'object') ? data.model : null;
        const mfg = data.identity?.manufacturer || data.manufacturer || modelObj?.manufacturer || 'Generic';
        const mdl = data.identity?.exact_model || (typeof data.model === 'string' ? data.model : modelObj?.model) || 'Equipment';
        const cleanMfg = mfg.replace(/[^a-zA-Z0-9_-]/g, '_');
        const cleanMdl = mdl.replace(/[^a-zA-Z0-9_-]/g, '_');
        const cat = modelObj?.category || data.identity?.category || '';
        const prefix = (cat === 'Meter') ? 'MET' : (cat === 'Battery') ? 'BAT' : (cat === 'Logger') ? 'COM' : (cat === 'Sensor') ? 'SEN' : (cat === 'Other' || cat === 'IO') ? 'OTH' : 'INV';
        currentDiscoveryFilename = `${prefix}_${cleanMfg}_${cleanMdl}.csv`;

        const regCount = getDiscoveryRegisterCount(data);
        if (discoveryRegistersBadge) {
            discoveryRegistersBadge.textContent = `${regCount} registers`;
        }

        const validationStatus = data.validation?.status || data.status || '';
        const isCompliant = data.success === true && validationStatus === 'VALIDATED_OFFLINE';
        if (!isCompliant) currentDiscoveryCsv = '';
        if (discoveryDownloadBtn) discoveryDownloadBtn.disabled = !currentDiscoveryCsv;
        if (discoveryCopyBtn) discoveryCopyBtn.disabled = !currentDiscoveryCsv;
        if (discoveryPillarsBadge) {
            if (isCompliant) {
                discoveryPillarsBadge.textContent = '5 Pillars Compliant';
                discoveryPillarsBadge.className = 'badge badge-success';
            } else {
                discoveryPillarsBadge.textContent = validationStatus || 'Partial Validation';
                discoveryPillarsBadge.className = 'badge badge-warning';
            }
        }

        if (discoveryDocMeta) {
            const docTitle = data.document?.title || data.document_title || data.document_url || data.fetch?.final_url || 'Local Source File';
            const rawSha = data.fetch?.sha256 || data.document_sha256 || '';
            const sha256 = rawSha ? rawSha.substring(0, 16) + '...' : '-';
            const confidence = data.identity?.confidence_score != null ? `${Math.round(data.identity.confidence_score * 100)}%` : '100%';
            discoveryDocMeta.innerHTML = `
                <div><strong>Source Document:</strong> ${escapeHtml(docTitle)}</div>
                <div style="display: flex; gap: 16px; margin-top: 4px; color: var(--text-secondary);">
                    <span><strong>Model:</strong> ${escapeHtml(mfg)} ${escapeHtml(mdl)}</span>
                    <span><strong>Confidence:</strong> ${escapeHtml(confidence)}</span>
                    <span><strong>SHA-256:</strong> <code>${escapeHtml(sha256)}</code></span>
                </div>
            `;
        }

        if (discoveryPreviewBody) {
            discoveryPreviewBody.innerHTML = '';
            const registers = getDiscoveryRows(data);
            const displayLimit = Math.min(registers.length, 300);
            for (let i = 0; i < displayLimit; i++) {
                const reg = registers[i];
                const tr = document.createElement('tr');
                const tagVal = reg.canonical_sunpm_tag ?? reg.Tag ?? '';
                const tagDisplay = tagVal ? `<code>${escapeHtml(tagVal)}</code>` : '<span style="color:var(--text-secondary);">-</span>';
                const addrVal = reg.address ?? reg.Address ?? '';
                const nameVal = reg.name ?? reg.Name ?? '';
                const typeVal = reg.data_type ?? reg.Type ?? 'U16';
                const factorVal = reg.factor ?? reg.Factor ?? 1.0;
                const unitVal = reg.unit ?? reg.Unit ?? '';
                const actionVal = reg.action_code ?? reg.Action ?? 4;
                tr.innerHTML = `
                    <td><code>${escapeHtml(addrVal)}</code></td>
                    <td>${escapeHtml(nameVal)}</td>
                    <td>${tagDisplay}</td>
                    <td>${escapeHtml(typeVal)}</td>
                    <td>${escapeHtml(factorVal)}</td>
                    <td>${escapeHtml(unitVal || '-')}</td>
                    <td>${escapeHtml(actionVal)}</td>
                `;
                discoveryPreviewBody.appendChild(tr);
            }
        }

        if (discoveryResultsSection && discoveryResultsSection.classList) {
            discoveryResultsSection.classList.remove('hidden');
        }
    }

    const discoveryRequest = requestSlot();
    function invalidateDiscovery() {
        discoveryRequest.cancel();
        currentDiscoveryCsv = '';
        currentDiscoveryEvidence = '';
        discoveryResultsSection?.classList.add('hidden');
        discoveryStatusBox?.classList.add('hidden');
        if (discoveryRunBtn) discoveryRunBtn.disabled = false;
    }
    discoveryQueryInput?.addEventListener('input', invalidateDiscovery);
    discoveryTargetSelect?.addEventListener('change', invalidateDiscovery);
    const discoveryQuickPills = document.getElementById('discoveryQuickPills');
    if (discoveryQuickPills && discoveryQuickPills.addEventListener) {
        discoveryQuickPills.addEventListener('click', (e) => {
            const btn = e.target.closest ? e.target.closest('.pill-btn') : null;
            if (!btn) return;
            const q = btn.getAttribute ? btn.getAttribute('data-query') : null;
            if (q && discoveryQueryInput) {
                invalidateDiscovery();
                discoveryQueryInput.value = q;
                if (discoveryQueryInput.focus) discoveryQueryInput.focus();
            }
        });
    }

    if (discoveryQueryInput && discoveryQueryInput.addEventListener) {
        discoveryQueryInput.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                if (e.preventDefault) e.preventDefault();
                if (discoveryRunBtn && discoveryRunBtn.click) discoveryRunBtn.click();
            }
        });
    }

    if (discoveryRunBtn && discoveryRunBtn.addEventListener) {
        discoveryRunBtn.addEventListener('click', async () => {
            const query = discoveryQueryInput ? discoveryQueryInput.value.trim() : '';
            if (!query) {
                showToast('Please enter an equipment reference.', 'error');
                if (discoveryQueryInput && discoveryQueryInput.focus) discoveryQueryInput.focus();
                return;
            }

            invalidateDiscovery();
            const signal = discoveryRequest.start();
            const targetFormat = discoveryTargetSelect ? discoveryTargetSelect.value : 'webdyn_sunpm';
            const ocrFallback = discoveryEnableOcr ? discoveryEnableOcr.checked : true;

            discoveryRunBtn.disabled = true;
            if (discoveryResultsSection && discoveryResultsSection.classList) {
                discoveryResultsSection.classList.add('hidden');
            }
            updateDiscoveryStatus('Discovery in progress', 'In progress...', 'badge-info', `Searching official vendor documentation for "${query}"...`);

            try {
                const res = await fetch('/api/discovery/lookup', {
                    method: 'POST',
                    signal,
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        query: query,
                        target_format: targetFormat,
                        ocr_fallback: ocrFallback
                    })
                });

                if (!res.ok) {
                    const err = await res.json().catch(() => ({ detail: 'HTTP Error ' + res.status }));
                    if (signal.aborted) return;
                    const errText = formatApiErrorDetail(err.detail, 'Error during discovery query.');
                    updateDiscoveryStatus('Discovery failed', 'Error', 'badge-error', errText);
                    showToast(errText, 'error');
                    return;
                }

                const data = await res.json();
                if (signal.aborted) return;
                const regCount = getDiscoveryRegisterCount(data);
                if (data.success) {
                    updateDiscoveryStatus(
                        'Discovery & Certification complete',
                        'Certified',
                        'badge-success',
                        `Definition successfully generated for ${data.identity?.manufacturer || data.manufacturer || ''} ${data.identity?.exact_model || (typeof data.model === 'string' ? data.model : '')} (${regCount} registers checked offline).`
                    );
                    renderDiscoveryResult(data);
                    showToast('Modbus definition generated and checked offline.', 'success');
                } else {
                    const errMsg = data.error_message || 'Could not extract a register table for this reference.';
                    updateDiscoveryStatus('Attention required', data.status || 'Unresolved', 'badge-warning', errMsg);
                    if (getDiscoveryRows(data).length > 0) {
                        renderDiscoveryResult(data);
                    }
                    showToast(errMsg, 'error');
                }
            } catch (err) {
                if (signal.aborted) return;
                updateDiscoveryStatus('Connection error', 'Error', 'badge-error', `Network error: ${err.message}`);
                showToast(`Network error: ${err.message}`, 'error');
            } finally {
                if (!signal.aborted) discoveryRunBtn.disabled = false;
            }
        });
    }

    if (discoveryManualFileInput && discoveryManualFileInput.addEventListener) {
        discoveryManualFileInput.addEventListener('change', async (e) => {
            const files = e.target ? e.target.files : null;
            if (!files || files.length === 0) return;
            const file = files[0];

            invalidateDiscovery();
            const signal = discoveryRequest.start();
            const targetFormat = discoveryTargetSelect ? discoveryTargetSelect.value : 'webdyn_sunpm';
            const ocrFallback = discoveryEnableOcr ? discoveryEnableOcr.checked : true;
            const query = discoveryQueryInput ? discoveryQueryInput.value.trim() : '';

            const formData = new FormData();
            formData.append('file', file);
            if (query) formData.append('query', query);
            formData.append('target_format', targetFormat);
            formData.append('ocr_fallback', ocrFallback ? 'true' : 'false');

            if (discoveryRunBtn) discoveryRunBtn.disabled = true;
            if (discoveryResultsSection && discoveryResultsSection.classList) {
                discoveryResultsSection.classList.add('hidden');
            }
            updateDiscoveryStatus('Local extraction in progress', 'In progress...', 'badge-info', `Analyzing and normalizing fallback file "${file.name}"...`);

            try {
                const res = await fetch('/api/discovery/upload', {
                    method: 'POST',
                    signal,
                    body: formData
                });

                if (!res.ok) {
                    const err = await res.json().catch(() => ({ detail: 'HTTP Error ' + res.status }));
                    if (signal.aborted) return;
                    const errText = formatApiErrorDetail(err.detail, 'Error processing file.');
                    updateDiscoveryStatus('Extraction failed', 'Error', 'badge-error', errText);
                    showToast(errText, 'error');
                    return;
                }

                const data = await res.json();
                if (signal.aborted) return;
                const regCount = getDiscoveryRegisterCount(data);
                if (data.success) {
                    updateDiscoveryStatus(
                        'Extraction & Certification complete',
                        'Certified',
                        'badge-success',
                        `Definition extracted successfully from ${file.name} (${regCount} registers).`
                    );
                    renderDiscoveryResult(data);
                    showToast('Definition generated and checked offline.', 'success');
                } else {
                    const errMsg = data.error_message || 'Validation failed on provided document.';
                    updateDiscoveryStatus('Attention required', data.status || 'Unresolved', 'badge-warning', errMsg);
                    if (getDiscoveryRows(data).length > 0) {
                        renderDiscoveryResult(data);
                    }
                    showToast(errMsg, 'error');
                }
            } catch (err) {
                if (signal.aborted) return;
                updateDiscoveryStatus('Processing error', 'Error', 'badge-error', `Network error: ${err.message}`);
                showToast(`Network error: ${err.message}`, 'error');
            } finally {
                if (!signal.aborted && discoveryRunBtn) discoveryRunBtn.disabled = false;
                if (!signal.aborted && discoveryManualFileInput) discoveryManualFileInput.value = '';
            }
        });
    }

    if (discoveryCopyBtn && discoveryCopyBtn.addEventListener) {
        discoveryCopyBtn.addEventListener('click', () => {
            if (!currentDiscoveryCsv) return;
            copyToClipboard(currentDiscoveryCsv, 'Definition CSV copied to clipboard!');
        });
    }

    if (discoveryDownloadBtn && discoveryDownloadBtn.addEventListener) {
        discoveryDownloadBtn.addEventListener('click', () => {
            if (!currentDiscoveryCsv) return;
            triggerDownload(currentDiscoveryCsv, currentDiscoveryFilename);
        });
    }

    if (discoveryEvidenceBtn && discoveryEvidenceBtn.addEventListener) {
        discoveryEvidenceBtn.addEventListener('click', () => {
            if (!currentDiscoveryEvidence) {
                showToast('No evidence report available.', 'info');
                return;
            }
            const blob = new Blob([currentDiscoveryEvidence], { type: 'text/markdown;charset=utf-8;' });
            const url = URL.createObjectURL(blob);
            const link = document.createElement('a');
            link.href = url;
            link.setAttribute('download', `${currentDiscoveryFilename.replace('.csv', '')}_EVIDENCE.md`);
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
            setTimeout(() => URL.revokeObjectURL(url), 1000);
            showToast('Cryptographic evidence report downloaded!', 'success');
        });
    }

