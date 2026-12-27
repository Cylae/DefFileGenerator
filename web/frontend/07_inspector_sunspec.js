    // =========================================================================
    // MODAL: Definition Inspector & Interactive Editor
    // =========================================================================
    const inspectModal = document.getElementById('inspectModal');
    const inspectModalFilename = document.getElementById('inspectModalFilename');
    const inspectModalMeta = document.getElementById('inspectModalMeta');
    const inspectTableBody = document.getElementById('inspectTableBody');
    const inspectCountBadge = document.getElementById('inspectCountBadge');
    const inspectPillarsBadge = document.getElementById('inspectPillarsBadge');
    const inspectDownloadLink = document.getElementById('inspectDownloadLink');
    const inspectBundleLink = document.getElementById('inspectBundleLink');
    const inspectFilterInput = document.getElementById('inspectFilterInput');
    const inspectEditModeBtn = document.getElementById('inspectEditModeBtn');
    const inspectAddRowBtn = document.getElementById('inspectAddRowBtn');
    const inspectCopyBtn = document.getElementById('inspectCopyBtn');
    const inspectSaveBtn = document.getElementById('inspectSaveBtn');
    const inspectAlertBox = document.getElementById('inspectAlertBox');
    const closeInspectModalBtn = document.getElementById('closeInspectModalBtn');
    const closeInspectModalFooterBtn = document.getElementById('closeInspectModalFooterBtn');
    const inspectActionsTh = document.getElementById('inspectActionsTh');
    const inspectSubTabs = document.getElementById('inspectSubTabs');
    const inspectTabRegisters = document.getElementById('inspectTabRegisters');
    const inspectTabIni = document.getElementById('inspectTabIni');
    const inspectTabWiring = document.getElementById('inspectTabWiring');
    const inspectPanelRegisters = document.getElementById('inspectPanelRegisters');
    const inspectPanelIni = document.getElementById('inspectPanelIni');
    const inspectPanelWiring = document.getElementById('inspectPanelWiring');
    const inspectIniStatusBadge = document.getElementById('inspectIniStatusBadge');
    const inspectIniReqBadge = document.getElementById('inspectIniReqBadge');
    const inspectIniVarBadge = document.getElementById('inspectIniVarBadge');
    const inspectIniCopyBtn = document.getElementById('inspectIniCopyBtn');
    const inspectIniOmittedBox = document.getElementById('inspectIniOmittedBox');
    const inspectIniRequestsBody = document.getElementById('inspectIniRequestsBody');
    const inspectIniRawPreview = document.getElementById('inspectIniRawPreview');
    const inspectIniPackingEfficiencyBadge = document.getElementById('inspectIniPackingEfficiencyBadge');
    const inspectIniPackingVisualizer = document.getElementById('inspectIniPackingVisualizer');
    const inspectScorecardBar = document.getElementById('inspectScorecardBar');
    const inspectBulkBar = document.getElementById('inspectBulkBar');
    const inspectUndoBtn = document.getElementById('inspectUndoBtn');
    const inspectRedoBtn = document.getElementById('inspectRedoBtn');
    const inspectSelectAllCheck = document.getElementById('inspectSelectAllCheck');
    const bulkFcSelect = document.getElementById('bulkFcSelect');
    const applyBulkFcBtn = document.getElementById('applyBulkFcBtn');
    const bulkActionSelect = document.getElementById('bulkActionSelect');
    const applyBulkActionBtn = document.getElementById('applyBulkActionBtn');
    const bulkUnitInput = document.getElementById('bulkUnitInput');
    const applyBulkUnitBtn = document.getElementById('applyBulkUnitBtn');
    const bulkOffsetInput = document.getElementById('bulkOffsetInput');
    const applyBulkOffsetBtn = document.getElementById('applyBulkOffsetBtn');
    const inspectWiringStatus = document.getElementById('inspectWiringStatus');
    const inspectWiringRangeCard = document.getElementById('inspectWiringRangeCard');
    const inspectWiringRangeImg = document.getElementById('inspectWiringRangeImg');
    const inspectWiringZoomBtn = document.getElementById('inspectWiringZoomBtn');
    const inspectWiringOpenLink = document.getElementById('inspectWiringOpenLink');
    const inspectWiringPlatesGrid = document.getElementById('inspectWiringPlatesGrid');
    const wiringZoomDialog = document.getElementById('wiringZoomDialog');
    const wiringZoomTitle = document.getElementById('wiringZoomTitle');
    const wiringZoomImg = document.getElementById('wiringZoomImg');
    const wiringZoomRawLink = document.getElementById('wiringZoomRawLink');

    let currentInspectData = null;
    let currentInspectTarget = null;
    let currentIniLoadedSelection = -1;
    let currentWiringLoadedSelection = -1;
    let currentIniRawText = '';
    let isInspectEditMode = false;
    let inspectSelection = 0;
    let undoStack = [];
    let redoStack = [];
    let selectedInspectRegs = new Set();
    let currentVisibleRegs = [];
    const MAX_UNDO_HISTORY = 50;
    const editableRegisterFields = new Set([
        'reg_type', 'address', 'data_type', 'name', 'tag', 'factor', 'offset', 'unit', 'action',
    ]);

    function cloneRegisters(regs) {
        return (regs || []).map(r => ({ ...r }));
    }

    function updateUndoRedoButtons() {
        if (inspectUndoBtn) inspectUndoBtn.disabled = undoStack.length === 0;
        if (inspectRedoBtn) inspectRedoBtn.disabled = redoStack.length === 0;
    }

    function pushUndoSnapshot() {
        if (!currentInspectData) return;
        undoStack.push(cloneRegisters(currentInspectData.registers));
        if (undoStack.length > MAX_UNDO_HISTORY) undoStack.shift();
        redoStack = [];
        updateUndoRedoButtons();
    }

    function computeClientScorecard(registers) {
        const regs = registers || [];
        const total = regs.length;
        if (total === 0) {
            return {
                score: 0,
                grade: 'F',
                dimensions: {
                    syntax_and_pillars: 0,
                    overlap_hygiene: 0,
                    semantic_tags: 0,
                    units_and_scaling: 0,
                    verification_and_packing: 0,
                },
                metrics: { tag_coverage_pct: 0, canonical_tag_pct: 0 },
            };
        }
        let tagged = 0;
        let validScaling = 0;
        const validFcs = new Set(['1', '2', '3', '4']);
        const validActions = new Set(['0', '1', '2', '4', '8', '9', '10']);
        let syntaxErrors = 0;
        const seenAddrs = new Set();
        let overlaps = 0;

        regs.forEach(r => {
            const fc = String(r.reg_type ?? '').trim();
            const act = String(r.action ?? '').trim();
            const addrStr = String(r.address ?? '').trim();
            const baseAddr = addrStr.split('_')[0];
            const addrNum = Number(baseAddr);
            if (!validFcs.has(fc) || !validActions.has(act) || baseAddr === '' || !Number.isInteger(addrNum) || addrNum < 0 || addrNum > 65535 || !String(r.name || '').trim()) {
                syntaxErrors++;
            }
            const key = `${fc}:${addrStr}`;
            if (seenAddrs.has(key)) overlaps++;
            else seenAddrs.add(key);

            if (String(r.tag || '').trim()) tagged++;
            const f = Number(r.factor);
            const o = Number(r.offset ?? 0);
            if (Number.isFinite(f) && f !== 0 && Number.isFinite(o)) validScaling++;
        });

        const syntaxPts = syntaxErrors === 0 ? 40 : Math.max(0, 40 - 10 * syntaxErrors);
        const overlapPts = Math.max(0, 15 - 5 * overlaps);
        const tagCov = tagged / total;
        const semanticPts = Math.round(20 * tagCov);
        const unitsScalingPts = Math.round(10 * (validScaling / total)) + 5;
        const packLoopPts = 6;
        const score = Math.max(0, Math.min(100, syntaxPts + overlapPts + semanticPts + unitsScalingPts + packLoopPts));
        const grade = score >= 95 ? 'A+' : (score >= 88 ? 'A' : (score >= 75 ? 'B' : (score >= 60 ? 'C' : (score >= 40 ? 'D' : 'F'))));
        return {
            score,
            grade,
            dimensions: {
                syntax_and_pillars: syntaxPts,
                overlap_hygiene: overlapPts,
                semantic_tags: semanticPts,
                units_and_scaling: unitsScalingPts,
                verification_and_packing: packLoopPts,
            },
            metrics: {
                tag_coverage_pct: Math.round(tagCov * 1000) / 10,
                canonical_tag_pct: Math.round(tagCov * 1000) / 10,
            },
        };
    }

    function refreshLiveScorecard() {
        if (!currentInspectData || !inspectScorecardBar) return;
        renderScorecardBar(inspectScorecardBar, computeClientScorecard(currentInspectData.registers));
    }

    function openWiringZoom(imageUrl, title) {
        if (!wiringZoomDialog || !isSafeAppUrl(imageUrl)) return;
        if (wiringZoomTitle) wiringZoomTitle.textContent = title || 'Wiring Diagram';
        if (wiringZoomImg) {
            wiringZoomImg.src = imageUrl;
            wiringZoomImg.alt = title || 'Wiring Diagram';
        }
        if (wiringZoomRawLink) wiringZoomRawLink.href = imageUrl;
        if (typeof wiringZoomDialog.showModal === 'function') {
            wiringZoomDialog.showModal();
        }
    }

    // Light-dismiss fallback for browsers without native <dialog closedby="any">
    if (
        wiringZoomDialog &&
        typeof HTMLDialogElement !== 'undefined' &&
        !('closedBy' in HTMLDialogElement.prototype) &&
        wiringZoomDialog.addEventListener
    ) {
        let zoomPressedOutside = false;
        const isOutsideDialog = (e) => {
            if (!wiringZoomDialog.getBoundingClientRect) return false;
            const r = wiringZoomDialog.getBoundingClientRect();
            return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
        };
        wiringZoomDialog.addEventListener('pointerdown', (e) => { zoomPressedOutside = isOutsideDialog(e); });
        wiringZoomDialog.addEventListener('pointerup', (e) => {
            if (zoomPressedOutside && isOutsideDialog(e) && typeof wiringZoomDialog.close === 'function') {
                wiringZoomDialog.close();
            }
        });
    }

    function setInspectSubTab(activeTab) {
        const tabs = [
            { key: 'registers', btn: inspectTabRegisters, panel: inspectPanelRegisters },
            { key: 'ini', btn: inspectTabIni, panel: inspectPanelIni },
            { key: 'wiring', btn: inspectTabWiring, panel: inspectPanelWiring },
        ];
        tabs.forEach(({ key, btn, panel }) => {
            const selected = key === activeTab;
            if (btn) btn.setAttribute('aria-selected', selected ? 'true' : 'false');
            if (panel) panel.hidden = !selected;
        });
        if (activeTab === 'ini') {
            loadInspectCompanionIni();
        } else if (activeTab === 'wiring') {
            loadInspectWiring();
        }
    }

    if (inspectTabRegisters) inspectTabRegisters.addEventListener('click', () => setInspectSubTab('registers'));
    if (inspectTabIni) inspectTabIni.addEventListener('click', () => setInspectSubTab('ini'));
    if (inspectTabWiring) inspectTabWiring.addEventListener('click', () => setInspectSubTab('wiring'));
    if (inspectSubTabs) {
        inspectSubTabs.addEventListener('keydown', (e) => {
            const order = ['registers', 'ini', 'wiring'];
            const btns = [inspectTabRegisters, inspectTabIni, inspectTabWiring];
            const currentIdx = btns.findIndex(b => b && b.getAttribute('aria-selected') === 'true');
            if (e.key === 'ArrowRight') {
                if (e.preventDefault) e.preventDefault();
                const nextIdx = (currentIdx + 1) % order.length;
                setInspectSubTab(order[nextIdx]);
                if (btns[nextIdx] && btns[nextIdx].focus) btns[nextIdx].focus();
            } else if (e.key === 'ArrowLeft') {
                if (e.preventDefault) e.preventDefault();
                const prevIdx = (currentIdx - 1 + order.length) % order.length;
                setInspectSubTab(order[prevIdx]);
                if (btns[prevIdx] && btns[prevIdx].focus) btns[prevIdx].focus();
            }
        });
    }

    async function loadInspectCompanionIni() {
        if (!currentInspectTarget || currentIniLoadedSelection === inspectSelection) return;
        const selection = inspectSelection;
        const { filename, source, relativePath } = currentInspectTarget;
        if (inspectIniStatusBadge) {
            inspectIniStatusBadge.textContent = 'Loading .ini...';
            inspectIniStatusBadge.className = 'badge';
        }
        if (inspectIniRequestsBody) {
            inspectIniRequestsBody.innerHTML = '<tr><td colspan="8" style="text-align: center; color: var(--text-secondary);">Loading WebdynSun Classic .ini...</td></tr>';
        }
        try {
            const res = await fetch(libraryFileUrl(filename, source, relativePath, 'companion-ini'));
            if (!res.ok) throw new Error(`HTTP ${res.status}`);
            const data = await res.json();
            if (selection !== inspectSelection) return;
            currentIniLoadedSelection = selection;
            currentIniRawText = data.raw_preview || '';

            if (inspectIniOmittedBox) {
                const omitted = data.omitted_64bit_registers || [];
                if (omitted.length > 0) {
                    const sample = omitted.slice(0, 5).map(r => `${r.name} (${r.data_type} @ ${r.address})`).join(', ');
                    inspectIniOmittedBox.innerHTML = `<strong>⚠️ ${omitted.length} 64-bit register(s) omitted in WebdynSun Classic .ini:</strong> ${escapeHtml(sample)}${omitted.length > 5 ? ' ...' : ''}`;
                    inspectIniOmittedBox.classList.remove('hidden');
                } else {
                    inspectIniOmittedBox.classList.add('hidden');
                }
            }

            if (!data.exists) {
                if (inspectIniStatusBadge) {
                    inspectIniStatusBadge.textContent = 'No .ini companion';
                    inspectIniStatusBadge.className = 'badge badge-warning';
                }
                if (inspectIniReqBadge) inspectIniReqBadge.textContent = '0 requests';
                if (inspectIniVarBadge) inspectIniVarBadge.textContent = '0 variables';
                if (inspectIniRequestsBody) {
                    inspectIniRequestsBody.innerHTML = '<tr><td colspan="8" style="text-align: center; color: var(--text-secondary);">No WebdynSun Classic .ini companion file found for this entry.</td></tr>';
                }
                if (inspectIniRawPreview) inspectIniRawPreview.textContent = '';
                return;
            }

            if (inspectIniStatusBadge) {
                inspectIniStatusBadge.textContent = data.verified ? `✓ ${data.ini_filename} PASS` : `⚠️ ${data.ini_filename} Issues`;
                inspectIniStatusBadge.className = `badge ${data.verified ? 'badge-success' : 'badge-error'}`;
            }
            if (inspectIniReqBadge) inspectIniReqBadge.textContent = `${data.request_count ?? 0} requests`;
            if (inspectIniVarBadge) inspectIniVarBadge.textContent = `${data.variable_count ?? 0} variables`;
            const effectiveBreakdown = data.packing_breakdown || currentInspectData?.packing_breakdown || null;
            if (inspectIniPackingEfficiencyBadge) {
                const eff = effectiveBreakdown?.packing_efficiency_pct;
                if (eff != null) {
                    inspectIniPackingEfficiencyBadge.textContent = `${eff}% packing`;
                    inspectIniPackingEfficiencyBadge.classList?.remove('hidden');
                } else {
                    inspectIniPackingEfficiencyBadge.classList?.add('hidden');
                }
            }
            if (inspectIniPackingVisualizer) {
                renderPackingVisualizer(inspectIniPackingVisualizer, effectiveBreakdown);
            }
            if (inspectIniRawPreview) inspectIniRawPreview.textContent = currentIniRawText;

            if (inspectIniRequestsBody) {
                inspectIniRequestsBody.innerHTML = '';
                const reqs = data.requests || [];
                if (reqs.length === 0) {
                    inspectIniRequestsBody.innerHTML = '<tr><td colspan="8" style="text-align: center; color: var(--text-secondary);">No request rows present.</td></tr>';
                } else {
                    reqs.forEach(r => {
                        const tr = document.createElement('tr');
                        tr.innerHTML = `
                            <td>${escapeHtml(r.reqIndex ?? '')}</td>
                            <td><code>${escapeHtml(r.reqName ?? '')}</code></td>
                            <td><code>FC ${escapeHtml(r.reqReadFctCode ?? '')}</code></td>
                            <td><code>${escapeHtml(r.reqWriteFctCode ?? '0')}</code></td>
                            <td><strong>${escapeHtml(r.reqStartRegister ?? '')}</strong></td>
                            <td>${escapeHtml(r.reqNbRegisters ?? '')}</td>
                            <td>${escapeHtml(r.reqEnableReading ?? '')}</td>
                            <td>${escapeHtml(r.reqEnableWriting ?? '')}</td>
                        `;
                        inspectIniRequestsBody.appendChild(tr);
                    });
                }
            }
        } catch (err) {
            if (selection === inspectSelection && inspectIniRequestsBody) {
                inspectIniRequestsBody.innerHTML = `<tr><td colspan="8" style="text-align: center; color: #ef4444;">Failed to load companion .ini: ${escapeHtml(err.message)}</td></tr>`;
            }
        }
    }

    async function loadInspectWiring() {
        if (!currentInspectTarget || currentWiringLoadedSelection === inspectSelection) return;
        const selection = inspectSelection;
        const { filename, source, relativePath } = currentInspectTarget;
        if (inspectWiringStatus) inspectWiringStatus.textContent = 'Loading wiring topology & matching HD CAD plates...';
        if (inspectWiringRangeCard) inspectWiringRangeCard.classList.add('hidden');
        if (inspectWiringPlatesGrid) inspectWiringPlatesGrid.innerHTML = '';

        try {
            const res = await fetch(libraryFileUrl(filename, source, relativePath, 'wiring'));
            if (!res.ok) throw new Error(`HTTP ${res.status}`);
            const data = await res.json();
            if (selection !== inspectSelection) return;
            currentWiringLoadedSelection = selection;

            if (data.has_range_diagram && isSafeAppUrl(data.range_image_url)) {
                if (inspectWiringStatus) {
                    inspectWiringStatus.textContent = `Topology diagram for ${data.manufacturer} ${data.model} (verify exact terminal numbers in the archived vendor manual).`;
                }
                if (inspectWiringRangeImg) {
                    inspectWiringRangeImg.src = data.range_image_url;
                    inspectWiringRangeImg.alt = `${data.manufacturer} ${data.model} wiring topology`;
                }
                if (inspectWiringOpenLink) inspectWiringOpenLink.href = data.range_image_url;
                if (inspectWiringRangeCard) inspectWiringRangeCard.classList.remove('hidden');
            } else if (inspectWiringStatus) {
                inspectWiringStatus.textContent = 'No per-range diagram mapped for this archive entry — consult matching HD CAD plates below.';
            }

            if (inspectWiringPlatesGrid) {
                const plates = (data.hd_plates || []).filter(p => isSafeAppUrl(p.image_url));
                if (plates.length === 0) {
                    inspectWiringPlatesGrid.innerHTML = '<div style="font-size: 0.85rem; color: var(--text-secondary);">No HD plates available.</div>';
                } else {
                    plates.forEach(plate => {
                        const card = document.createElement('div');
                        card.className = 'wiring-plate-card';
                        card.innerHTML = `
                            <span class="badge badge-info" style="align-self: flex-start;">${escapeHtml(plate.category || 'Atlas')}</span>
                            <div style="font-size: 0.85rem; font-weight: 600;">${escapeHtml(plate.title || plate.filename)}</div>
                            <div style="display: flex; gap: 6px; margin-top: auto;">
                                <button type="button" class="btn btn-primary btn-sm open-plate-zoom-btn">🔍 View HD Plate</button>
                                <a href="${escapeHtml(plate.image_url)}" target="_blank" rel="noopener noreferrer" class="btn btn-secondary btn-sm">↗️ PNG</a>
                            </div>
                        `;
                        const zoomBtn = card.querySelector('.open-plate-zoom-btn');
                        if (zoomBtn) {
                            zoomBtn.addEventListener('click', () => openWiringZoom(plate.image_url, plate.title));
                        }
                        inspectWiringPlatesGrid.appendChild(card);
                    });
                }
            }
        } catch (err) {
            if (selection === inspectSelection && inspectWiringStatus) {
                inspectWiringStatus.textContent = `Failed to load wiring diagram: ${err.message}`;
            }
        }
    }

    if (inspectIniCopyBtn) {
        inspectIniCopyBtn.addEventListener('click', () => {
            if (!currentIniRawText) return;
            copyToClipboard(currentIniRawText, 'WebdynSun Classic .ini preview copied!');
        });
    }
    if (inspectWiringZoomBtn) {
        inspectWiringZoomBtn.addEventListener('click', () => {
            const rawSrc = inspectWiringRangeImg && (inspectWiringRangeImg.getAttribute?.('src') || inspectWiringRangeImg.src);
            if (rawSrc) {
                openWiringZoom(rawSrc, inspectWiringRangeImg.alt || 'Wiring Topology');
            }
        });
    }
    if (inspectWiringRangeImg) {
        inspectWiringRangeImg.addEventListener('click', () => {
            const rawSrc = inspectWiringRangeImg.getAttribute?.('src') || inspectWiringRangeImg.src;
            if (rawSrc) {
                openWiringZoom(rawSrc, inspectWiringRangeImg.alt || 'Wiring Topology');
            }
        });
    }

    let returnFocus;
    let editRevision = 0;
    function invalidateEditedCsv() {
        editRevision++;
        currentInspectData.dirty = true;
        currentInspectData.csv_content = '';
        if (inspectCopyBtn) inspectCopyBtn.disabled = true;
        if (inspectBundleLink) inspectBundleLink.classList.add('hidden');
        if (inspectDownloadLink) inspectDownloadLink.classList.add('hidden');
        if (inspectPillarsBadge) {
            inspectPillarsBadge.textContent = 'Re-validation required';
            inspectPillarsBadge.className = 'badge badge-warning';
        }
        inspectAlertBox?.classList.add('hidden');
    }

    function closeInspectModal() {
        inspectSelection += 1;
        if (inspectModal) inspectModal.classList.add('hidden');
        returnFocus?.focus?.();
        currentInspectData = null;
        currentInspectTarget = null;
        currentIniLoadedSelection = -1;
        currentWiringLoadedSelection = -1;
        currentIniRawText = '';
        isInspectEditMode = false;
        undoStack = [];
        redoStack = [];
        selectedInspectRegs.clear();
        currentVisibleRegs = [];
        updateUndoRedoButtons();
    }
    inspectModal?.addEventListener('keydown', event => {
        if (event.key === 'Escape') closeInspectModal();
        if (event.key !== 'Tab') return;
        const controls = [...inspectModal.querySelectorAll('button:not(:disabled), input, a[href], select')]
            .filter(control => control.getClientRects().length);
        const first = controls[0], last = controls[controls.length - 1];
        if (document.activeElement === (event.shiftKey ? first : last)) {
            event.preventDefault();
            (event.shiftKey ? last : first)?.focus();
        }
    });
    if (closeInspectModalBtn) closeInspectModalBtn.addEventListener('click', closeInspectModal);
    if (closeInspectModalFooterBtn) closeInspectModalFooterBtn.addEventListener('click', closeInspectModal);

    function updateInspectEditModeUI() {
        if (inspectEditModeBtn) {
            inspectEditModeBtn.textContent = isInspectEditMode ? '👁️ View Mode' : '✏️ Edit Mode';
            inspectEditModeBtn.className = `btn btn-sm ${isInspectEditMode ? 'btn-primary' : 'btn-secondary'}`;
        }
        if (inspectAddRowBtn) inspectAddRowBtn.classList.toggle('hidden', !isInspectEditMode);
        if (inspectSaveBtn) inspectSaveBtn.classList.toggle('hidden', !isInspectEditMode);
        if (inspectBulkBar) inspectBulkBar.classList.toggle('hidden', !isInspectEditMode);
        if (inspectActionsTh) inspectActionsTh.classList.toggle('hidden', !isInspectEditMode);
        updateUndoRedoButtons();
    }

    if (inspectEditModeBtn) {
        inspectEditModeBtn.addEventListener('click', () => {
            if (!currentInspectData) return;
            isInspectEditMode = !isInspectEditMode;
            updateInspectEditModeUI();
            applyInspectFilter();
        });
    }

    if (inspectUndoBtn) {
        inspectUndoBtn.addEventListener('click', () => {
            if (!currentInspectData || undoStack.length === 0) return;
            redoStack.push(cloneRegisters(currentInspectData.registers));
            currentInspectData.registers = undoStack.pop();
            selectedInspectRegs.clear();
            invalidateEditedCsv();
            updateUndoRedoButtons();
            applyInspectFilter();
            refreshLiveScorecard();
            if (inspectCountBadge) inspectCountBadge.textContent = `${currentInspectData.registers.length} registers`;
        });
    }

    if (inspectRedoBtn) {
        inspectRedoBtn.addEventListener('click', () => {
            if (!currentInspectData || redoStack.length === 0) return;
            undoStack.push(cloneRegisters(currentInspectData.registers));
            currentInspectData.registers = redoStack.pop();
            selectedInspectRegs.clear();
            invalidateEditedCsv();
            updateUndoRedoButtons();
            applyInspectFilter();
            refreshLiveScorecard();
            if (inspectCountBadge) inspectCountBadge.textContent = `${currentInspectData.registers.length} registers`;
        });
    }

    if (inspectSelectAllCheck) {
        inspectSelectAllCheck.addEventListener('change', () => {
            if (!currentInspectData) return;
            if (inspectSelectAllCheck.checked) {
                currentVisibleRegs.forEach(r => selectedInspectRegs.add(r));
            } else {
                currentVisibleRegs.forEach(r => selectedInspectRegs.delete(r));
            }
            applyInspectFilter();
        });
    }

    function applyBulkMutation(mutator, emptyMsg) {
        if (!currentInspectData) return;
        const targets = selectedInspectRegs.size > 0
            ? currentInspectData.registers.filter(r => selectedInspectRegs.has(r))
            : currentVisibleRegs;
        if (targets.length === 0) {
            showToast(emptyMsg || 'No target registers selected.', 'warning');
            return;
        }
        pushUndoSnapshot();
        invalidateEditedCsv();
        targets.forEach(mutator);
        applyInspectFilter();
        refreshLiveScorecard();
        showToast(`Updated ${targets.length} register(s)`, 'info');
    }

    if (applyBulkFcBtn) {
        applyBulkFcBtn.addEventListener('click', () => {
            const fc = bulkFcSelect?.value;
            if (!fc) return;
            applyBulkMutation(r => { r.reg_type = fc; });
        });
    }
    if (applyBulkActionBtn) {
        applyBulkActionBtn.addEventListener('click', () => {
            const act = bulkActionSelect?.value;
            if (act == null || act === '') return;
            applyBulkMutation(r => { r.action = act; });
        });
    }
    if (applyBulkUnitBtn) {
        applyBulkUnitBtn.addEventListener('click', () => {
            const unitVal = (bulkUnitInput?.value ?? '').trim();
            applyBulkMutation(r => { r.unit = unitVal; });
        });
    }
    if (applyBulkOffsetBtn) {
        applyBulkOffsetBtn.addEventListener('click', () => {
            const delta = Number(bulkOffsetInput?.value ?? 0);
            if (!Number.isInteger(delta)) {
                showToast('Enter an integer address offset.', 'error');
                return;
            }
            applyBulkMutation(r => {
                const raw = String(r.address ?? '').trim();
                const parts = raw.split('_');
                const base = Number(parts[0]);
                if (parts[0] !== '' && Number.isInteger(base)) {
                    const shifted = Math.max(0, Math.min(65535, base + delta));
                    r.address = parts.length > 1 ? `${shifted}_${parts.slice(1).join('_')}` : shifted;
                }
            });
        });
    }

    if (inspectAddRowBtn) {
        inspectAddRowBtn.addEventListener('click', () => {
            if (!currentInspectData) return;
            pushUndoSnapshot();
            invalidateEditedCsv();
            const newIndex = (currentInspectData.registers.length || 0) + 1;
            currentInspectData.registers.push({
                index: newIndex,
                reg_type: '3',
                address: 40000 + newIndex,
                data_type: 'U16',
                operation: '',
                name: `Register_${newIndex}`,
                tag: '',
                factor: '1.000000',
                offset: '0.000000',
                unit: '',
                action: '4'
            });
            applyInspectFilter();
            refreshLiveScorecard();
            if (inspectCountBadge) {
                inspectCountBadge.textContent = `${currentInspectData.registers.length} registers`;
            }
        });
    }

    if (inspectCopyBtn) {
        inspectCopyBtn.addEventListener('click', async () => {
            if (!currentInspectData || !currentInspectData.csv_content) return;
            try {
                await navigator.clipboard.writeText(currentInspectData.csv_content);
                showToast('Definition CSV copied to clipboard!', 'success');
            } catch (_) {
                showToast('Could not copy to clipboard', 'warning');
            }
        });
    }

    if (inspectSaveBtn) {
        inspectSaveBtn.addEventListener('click', async () => {
            if (!currentInspectData) return;
            const selection = inspectSelection;

            const revision = editRevision;
            const restoreSaveFocus = document.activeElement === inspectSaveBtn;
            inspectSaveBtn.disabled = true;
            inspectSaveBtn.textContent = 'Re-validating...';

            try {
                const payload = {
                    filename: currentInspectData.filename,
                    forced_write: currentInspectData.header?.forced_write || '',
                    protocol: currentInspectData.header ? currentInspectData.header.protocol : 'Modbus',
                    category: currentInspectData.category || 'Inverter',
                    manufacturer: currentInspectData.manufacturer || 'Vendor',
                    model: currentInspectData.model || 'Model',
                    registers: currentInspectData.registers,
                    auto_tag: false
                };
                const res = await fetch('/api/definition/revalidate', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(payload)
                });
                if (!res.ok) {
                    const errData = await res.json().catch(() => ({}));
                    throw new Error(formatApiErrorDetail(errData.detail, `HTTP ${res.status}: ${res.statusText}`));
                }
                const data = await res.json();
                if (selection !== inspectSelection) return;

                if (revision !== editRevision) return;
                if (data.is_valid !== true) invalidateEditedCsv();
                currentInspectData.dirty = data.is_valid !== true;
                currentInspectData.csv_content = data.is_valid ? data.csv_content : '';
                if (inspectCopyBtn) inspectCopyBtn.disabled = currentInspectData.dirty;
                inspectDownloadLink?.classList.toggle('hidden', currentInspectData.dirty);
                inspectBundleLink?.classList.add('hidden');
                currentInspectData.register_count = data.register_count;
                currentInspectData.pillars_valid = data.is_valid;
                currentInspectData.isEdited = true;

                if (inspectPillarsBadge) {
                    inspectPillarsBadge.textContent = data.is_valid ? '✓ 5 Pillars PASS' : '⚠️ 5 Pillars Issues';
                    inspectPillarsBadge.className = `badge ${data.is_valid ? 'badge-success' : 'badge-error'}`;
                }
                if (inspectCountBadge) {
                    inspectCountBadge.textContent = `${data.register_count} registers`;
                }
                if (inspectScorecardBar && data.scorecard) {
                    renderScorecardBar(inspectScorecardBar, data.scorecard);
                }
                if (data.packing_breakdown && inspectIniPackingVisualizer) {
                    renderPackingVisualizer(inspectIniPackingVisualizer, data.packing_breakdown);
                }
                if (inspectAlertBox) {
                    if (data.is_valid) {
                        inspectAlertBox.className = 'alert alert-success';
                        inspectAlertBox.textContent = '✓ Definition validated and complies with Apollo 5 Pillars.';
                    } else {
                        inspectAlertBox.className = 'alert alert-error';
                        inspectAlertBox.textContent = `Issues detected: ${data.issues.slice(0, 3).join(', ')}`;
                    }
                    inspectAlertBox.classList.remove('hidden');
                }
                showToast(data.is_valid ? 'Definition successfully re-validated!' : 'Validation failed', data.is_valid ? 'success' : 'error');
            } catch (err) {
                if (selection === inspectSelection) {
                    showToast(`Re-validation error: ${err.message}`, 'error');
                }
            } finally {
                if (selection === inspectSelection) {
                    inspectSaveBtn.disabled = false;
                    if (restoreSaveFocus && document.activeElement === document.body) inspectSaveBtn.focus();
                    inspectSaveBtn.textContent = '💾 Save & Re-validate';
                }
            }
        });
    }

    function renderInspectRows(registers) {
        if (!inspectTableBody) return;
        inspectTableBody.innerHTML = '';
        currentVisibleRegs = Array.isArray(registers) ? registers : [];
        if (!registers || registers.length === 0) {
            inspectTableBody.innerHTML = '<tr><td colspan="11" style="text-align: center; color: var(--text-secondary);">No registers match query.</td></tr>';
            return;
        }

        const maxDisplay = 1000;
        const displayList = registers.slice(0, maxDisplay);
        const indexes = new Map(currentInspectData?.registers.map((reg, index) => [reg, index]));

        displayList.forEach((reg, i) => {
            const tr = document.createElement('tr');
            const origIdx = indexes.get(reg) ?? i;
            tr.setAttribute('data-idx', i);
            tr.setAttribute('data-orig-idx', origIdx);

            if (isInspectEditMode) {
                const isChecked = selectedInspectRegs.has(reg) ? 'checked' : '';
                tr.innerHTML = `
                    <td style="color: var(--text-secondary); font-size: 0.75rem; white-space: nowrap;">
                        <input type="checkbox" class="row-select-check" aria-label="Select row ${origIdx + 1}" ${isChecked}> ${origIdx + 1}
                    </td>
                    <td><input type="text" name="reg_type" aria-label="FC row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.reg_type ?? '3')}" style="width: 38px;"></td>
                    <td><input type="text" name="address" aria-label="Address row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.address ?? '')}" style="width: 70px;"></td>
                    <td><input type="text" name="data_type" aria-label="Type row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.data_type || 'U16')}" style="width: 65px;"></td>
                    <td><input type="text" name="name" aria-label="Name row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.name || '')}"></td>
                    <td><input type="text" name="tag" aria-label="Tag row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.tag || '')}"></td>
                    <td><input type="text" name="factor" aria-label="Factor row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.factor ?? '1.000000')}" style="width: 75px;"></td>
                    <td><input type="text" name="offset" aria-label="Offset row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.offset ?? '0.000000')}" style="width: 65px;"></td>
                    <td><input type="text" name="unit" aria-label="Unit row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.unit || '')}" style="width: 55px;"></td>
                    <td><input type="text" name="action" aria-label="Action row ${origIdx + 1}" class="cell-input" value="${escapeHtml(reg.action ?? '4')}" style="width: 38px;"></td>
                    <td><button type="button" class="btn-text del-row-btn" aria-label="Delete row ${origIdx + 1}" style="color: #ef4444; font-size: 1rem;">&times;</button></td>
                `;
                const selCheck = tr.querySelector('.row-select-check');
                if (selCheck && selCheck.addEventListener) {
                    selCheck.addEventListener('change', () => {
                        if (selCheck.checked) selectedInspectRegs.add(reg);
                        else selectedInspectRegs.delete(reg);
                    });
                }
                tr.addEventListener('input', ({ target }) => {
                    if (editableRegisterFields.has(target.name) && currentInspectData?.registers.includes(reg)) {
                        pushUndoSnapshot();
                        invalidateEditedCsv();
                        reg[target.name] = target.value;
                        refreshLiveScorecard();
                    }
                });
                const delBtn = tr.querySelector('.del-row-btn');
                if (delBtn) {
                    delBtn.addEventListener('click', () => {
                        const targetIdx = currentInspectData.registers.indexOf(reg);
                        if (targetIdx !== -1) {
                            pushUndoSnapshot();
                            invalidateEditedCsv();
                            selectedInspectRegs.delete(reg);
                            currentInspectData.registers.splice(targetIdx, 1);
                            applyInspectFilter();
                            refreshLiveScorecard();
                            if (inspectCountBadge) {
                                inspectCountBadge.textContent = `${currentInspectData.registers.length} registers`;
                            }
                        }
                    });
                }
            } else {
                const tagBadge = reg.tag ? `<span class="tag-pill">${escapeHtml(reg.tag)}</span>` : '<span style="color: var(--text-secondary);">-</span>';
                tr.innerHTML = `
                    <td style="color: var(--text-secondary); font-size: 0.75rem;">${origIdx + 1}</td>
                    <td><code>${escapeHtml(reg.reg_type ?? '3')}</code></td>
                    <td><strong>${escapeHtml(reg.address ?? '')}</strong></td>
                    <td><span class="badge" style="background: rgba(255,255,255,0.06); font-size: 0.75rem;">${escapeHtml(reg.data_type || '')}</span></td>
                    <td>${escapeHtml(reg.name || '')}</td>
                    <td>${tagBadge}</td>
                    <td style="font-family: monospace; font-size: 0.8rem;">${escapeHtml(reg.factor ?? '1.000000')}</td>
                    <td style="font-family: monospace; font-size: 0.8rem;">${escapeHtml(reg.offset ?? '0.000000')}</td>
                    <td>${escapeHtml(reg.unit || '')}</td>
                    <td><code>${escapeHtml(reg.action ?? '4')}</code></td>
                `;
            }
            inspectTableBody.appendChild(tr);
        });

        if (registers.length > maxDisplay) {
            const trMore = document.createElement('tr');
            trMore.innerHTML = `<td colspan="11" style="text-align: center; color: var(--text-secondary); font-style: italic;">... and ${registers.length - maxDisplay} more registers</td>`;
            inspectTableBody.appendChild(trMore);
        }
    }

    async function openInspectModal(filename, source, relativePath) {
        if (!inspectModal) return;
        const selection = ++inspectSelection;
        returnFocus = document.activeElement;
        inspectBundleLink?.classList.remove('hidden');
        inspectDownloadLink?.classList.remove('hidden');
        if (inspectCopyBtn) inspectCopyBtn.disabled = false;
        currentInspectTarget = { filename, source, relativePath };
        currentIniLoadedSelection = -1;
        currentWiringLoadedSelection = -1;
        currentIniRawText = '';
        setInspectSubTab('registers');
        inspectModal.classList.remove('hidden');
        closeInspectModalBtn?.focus?.();
        if (inspectModalFilename) inspectModalFilename.textContent = filename;
        if (inspectCountBadge) inspectCountBadge.textContent = 'Loading…';
        if (inspectPillarsBadge) {
            inspectPillarsBadge.textContent = 'Not checked';
            inspectPillarsBadge.className = 'badge';
        }
        if (inspectModalMeta) inspectModalMeta.textContent = 'Loading definition metadata...';
        if (inspectTableBody) inspectTableBody.innerHTML = '<tr><td colspan="11" style="text-align: center; color: var(--text-secondary);">Loading registers...</td></tr>';
        if (inspectDownloadLink) {
            inspectDownloadLink.href = libraryFileUrl(filename, source, relativePath);
            inspectDownloadLink.setAttribute('download', filename);
        }
        if (inspectBundleLink) {
            inspectBundleLink.href = libraryFileUrl(filename, source, relativePath, 'bundle');
        }
        if (inspectAlertBox) inspectAlertBox.classList.add('hidden');
        if (inspectFilterInput) inspectFilterInput.value = '';
        if (inspectSaveBtn) {
            inspectSaveBtn.disabled = false;
            inspectSaveBtn.textContent = '💾 Save & Re-validate';
        }

        currentInspectData = null;
        isInspectEditMode = false;
        undoStack = [];
        redoStack = [];
        selectedInspectRegs.clear();
        currentVisibleRegs = [];
        if (inspectScorecardBar) {
            inspectScorecardBar.classList?.add('hidden');
            inspectScorecardBar.innerHTML = '';
        }
        updateInspectEditModeUI();

        try {
            const res = await fetch(libraryFileUrl(filename, source, relativePath, true));
            if (!res.ok) throw new Error(`HTTP ${res.status}: ${res.statusText}`);
            const data = await res.json();
            if (selection !== inspectSelection) return;
            currentInspectData = data;

            if (inspectModalMeta) {
                const metaText = `${data.manufacturer} • ${data.model} • ${data.category} • ${data.size_kb} KB`;
                inspectModalMeta.textContent = metaText;
            }
            if (inspectCountBadge) {
                inspectCountBadge.textContent = `${data.register_count} registers`;
            }
            if (inspectPillarsBadge) {
                inspectPillarsBadge.textContent = data.pillars_valid ? '✓ 5 Pillars PASS' : '⚠️ 5 Pillars Issues';
                inspectPillarsBadge.className = `badge ${data.pillars_valid ? 'badge-success' : 'badge-error'}`;
            }
            if (inspectScorecardBar) {
                renderScorecardBar(inspectScorecardBar, data.scorecard || computeClientScorecard(data.registers));
            }
            if (inspectIniPackingVisualizer && data.packing_breakdown) {
                renderPackingVisualizer(inspectIniPackingVisualizer, data.packing_breakdown);
            }

            renderInspectRows(data.registers);
        } catch (err) {
            if (selection === inspectSelection && inspectTableBody) {
                if (inspectModalMeta) inspectModalMeta.textContent = 'Definition unavailable';
                if (inspectCountBadge) inspectCountBadge.textContent = '—';
                inspectTableBody.innerHTML = `<tr><td colspan="11" style="text-align: center; color: #ef4444;">Failed to load definition: ${escapeHtml(err.message)}</td></tr>`;
            }
        }
    }

    function applyInspectFilter() {
        if (!currentInspectData) return;
        const q = inspectFilterInput ? inspectFilterInput.value.trim().toLowerCase() : '';
        if (!q) {
            renderInspectRows(currentInspectData.registers);
            return;
        }
        const filtered = currentInspectData.registers.filter(r =>
            (r.name && r.name.toLowerCase().includes(q)) ||
            (r.tag && r.tag.toLowerCase().includes(q)) ||
            (r.address != null && String(r.address).includes(q)) ||
            (r.data_type && r.data_type.toLowerCase().includes(q))
        );
        renderInspectRows(filtered);
    }

    if (inspectDownloadLink && inspectDownloadLink.addEventListener) {
        inspectDownloadLink.addEventListener('click', (e) => {
            if (currentInspectData?.dirty) {
                e.preventDefault();
                return;
            }
            if (currentInspectData && currentInspectData.isEdited && currentInspectData.csv_content) {
                if (e && e.preventDefault) e.preventDefault();
                triggerDownload(currentInspectData.csv_content, currentInspectData.filename || 'definition.csv');
            }
        });
    }

    if (inspectFilterInput) {
        inspectFilterInput.addEventListener('input', applyInspectFilter);
    }

    if (libraryTableBody) {
        libraryTableBody.addEventListener('click', (e) => {
            const btn = e.target.closest('.inspect-lib-btn');
            if (btn) {
                const fname = btn.getAttribute('data-file');
                if (fname) openInspectModal(fname, btn.getAttribute('data-source'), btn.getAttribute('data-relative-path'));
            }
        });
    }

    // =========================================================================
    // TAB SUNSPEC: SunSpec Protocol Studio & Relevance Evaluator
    // =========================================================================
    const sunspecDropZone = document.getElementById('sunspecDropZone');
    const sunspecFileInput = document.getElementById('sunspecFileInput');
    const sunspecFileDetails = document.getElementById('sunspecFileDetails');
    const sunspecFileName = document.getElementById('sunspecFileName');
    const sunspecRemoveFileBtn = document.getElementById('sunspecRemoveFileBtn');
    const sunspecEvaluateBtn = document.getElementById('sunspecEvaluateBtn');
    const sunspecGenerateBtn = document.getElementById('sunspecGenerateBtn');
    const sunspecResultsSection = document.getElementById('sunspecResultsSection');
    const sunspecGateBadge = document.getElementById('sunspecGateBadge');
    const sunspecModelsBadge = document.getElementById('sunspecModelsBadge');
    const sunspecReasonBox = document.getElementById('sunspecReasonBox');
    const sunspecDetectedPills = document.getElementById('sunspecDetectedPills');
    const sunspecTargetsList = document.getElementById('sunspecTargetsList');
    const sunspecErrorBox = document.getElementById('sunspecErrorBox');
    const sunspecErrorMessage = document.getElementById('sunspecErrorMessage');

    const sunSpecRequest = requestSlot();
    let sunspecSelectedFile = null;
    function invalidateSunSpec() {
        sunSpecRequest.cancel();
        sunspecResultsSection?.classList.add('hidden');
        if (sunspecEvaluateBtn) sunspecEvaluateBtn.disabled = false;
        if (sunspecGenerateBtn) sunspecGenerateBtn.disabled = false;
    }
    for (const id of ['sunspecQueryInput', 'sunspecGateModeSelect', 'sunspecStudioBaseSelect', 'sunspecStudioPortsInput']) {
        document.getElementById(id)?.addEventListener('input', invalidateSunSpec);
    }

    setupDropZone(sunspecDropZone, sunspecFileInput, (file) => {
        invalidateSunSpec();
        sunspecSelectedFile = file;
        sunspecFileName.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
        sunspecDropZone.classList.add('hidden');
        sunspecFileDetails.classList.remove('hidden');
    });

    if (sunspecRemoveFileBtn) {
        sunspecRemoveFileBtn.addEventListener('click', () => {
            invalidateSunSpec();
            sunspecSelectedFile = null;
            if (sunspecFileInput) sunspecFileInput.value = '';
            sunspecDropZone.classList.remove('hidden');
            sunspecFileDetails.classList.add('hidden');
        });
    }

    async function runSunSpecEvaluation(autoGenerate = false) {
        invalidateSunSpec();
        const signal = sunSpecRequest.start();
        const query = (document.getElementById('sunspecQueryInput')?.value || '').trim();
        const mode = document.getElementById('sunspecGateModeSelect')?.value || 'auto';
        const base = document.getElementById('sunspecStudioBaseSelect')?.value || '40000';
        const ports = document.getElementById('sunspecStudioPortsInput')?.value || '0';

        if (!Number.isInteger(Number(ports)) || Number(ports) < 0 || Number(ports) > 64) {
            showToast('Enter a whole number of MPPT ports from 0 to 64.', 'error');
            return;
        }
        if (!sunspecSelectedFile && !query) {
            showToast('Please upload a PICS document or enter an equipment query', 'warning');
            return;
        }

        if (sunspecErrorBox) sunspecErrorBox.classList.add('hidden');
        if (sunspecEvaluateBtn) sunspecEvaluateBtn.disabled = true;
        if (sunspecGenerateBtn) sunspecGenerateBtn.disabled = true;

        const formData = new FormData();
        if (sunspecSelectedFile) formData.append('file', sunspecSelectedFile);
        formData.append('query', query);
        formData.append('mode', mode);
        formData.append('base_address', base);
        formData.append('mppt_ports', ports);

        try {
            const res = await fetch('/api/sunspec/evaluate', {
                method: 'POST',
                signal,
                body: formData
            });
            if (!res.ok) {
                const errData = await res.json().catch(() => ({}));
                throw new Error(errorDetailText(errData.detail, `HTTP ${res.status}`));
            }
            const data = await res.json();
            if (signal.aborted) return;
            renderSunSpecResults(data, autoGenerate, signal);
        } catch (err) {
            if (signal.aborted) return;
            showToast(`SunSpec evaluation error: ${err.message}`, 'error');
            if (sunspecErrorBox && sunspecErrorMessage) {
                sunspecErrorMessage.textContent = err.message;
                sunspecErrorBox.classList.remove('hidden');
            }
        } finally {
            if (!signal.aborted && sunspecEvaluateBtn) sunspecEvaluateBtn.disabled = false;
            if (!signal.aborted && sunspecGenerateBtn) sunspecGenerateBtn.disabled = false;
        }
    }

    function renderSunSpecResults(data, autoGenerate, signal) {
        if (!sunspecResultsSection) return;
        sunspecResultsSection.classList.remove('hidden');

        if (sunspecGateBadge) {
            if (data.should_generate) {
                sunspecGateBadge.textContent = data.is_forced ? '⚡ FORCED: Manual SunSpec' : '✓ GATE PASS: SunSpec Relevant';
                sunspecGateBadge.className = 'badge badge-success';
            } else {
                sunspecGateBadge.textContent = '⚠️ GATE REJECT: Skipped';
                sunspecGateBadge.className = 'badge badge-warning';
            }
        }

        if (sunspecModelsBadge) {
            sunspecModelsBadge.textContent = `${(data.detected_models || []).length} Models Detected`;
        }

        if (sunspecReasonBox) {
            sunspecReasonBox.innerHTML = `<strong>Gate Decision Reason:</strong> ${escapeHtml(data.reason || 'None')}`;
        }

        if (sunspecDetectedPills) {
            sunspecDetectedPills.innerHTML = '';
            if (!data.detected_models || data.detected_models.length === 0) {
                sunspecDetectedPills.innerHTML = '<span style="color: var(--text-secondary); font-size: 0.85rem;">No explicit SunSpec Model IDs detected.</span>';
            } else {
                const modelNames = {
                    1: 'Common Model',
                    101: '1-Phase Inverter',
                    102: 'Split-Phase Inverter',
                    103: '3-Phase Inverter',
                    120: 'Nameplate',
                    123: 'Immediate Controls',
                    124: 'Storage Controls',
                    160: 'Multiple MPPT',
                    201: '1-Phase Meter',
                    203: '3-Phase Wye Meter',
                    204: '3-Phase Delta Meter',
                    701: 'DER AC Measurements',
                    702: 'DER Capacity',
                    704: 'DER Controls',
                    714: 'DER DC Multiple Ports',
                    802: 'BESS Battery Base'
                };
                data.detected_models.forEach(id => {
                    const span = document.createElement('span');
                    span.className = 'model-pill';
                    span.textContent = `Model ${id} (${modelNames[id] || 'SunSpec Point'})`;
                    sunspecDetectedPills.appendChild(span);
                });
            }
        }

        if (sunspecTargetsList) {
            sunspecTargetsList.innerHTML = '';
            if (data.success !== true || data.should_generate !== true || !Array.isArray(data.targets) || data.targets.length === 0) {
                sunspecTargetsList.innerHTML = '<span style="color: var(--text-secondary); font-size: 0.85rem;">No SunSpec targets planned for generation.</span>';
            } else {
                data.targets.forEach(tgt => {
                    const card = document.createElement('div');
                    card.className = 'sunspec-target-card';
                    card.innerHTML = `
                        <div>
                            <div style="font-weight: 600; font-size: 0.95rem;">${escapeHtml(tgt.filename)}</div>
                            <div style="font-size: 0.8rem; color: var(--text-secondary); margin-top: 2px;">
                                Profile: <strong>${escapeHtml(tgt.profile)}</strong> • Topology: <strong>${escapeHtml(tgt.topology)}</strong> • Models: <code>${escapeHtml((tgt.model_ids || []).join(', '))}</code> • Base: ${escapeHtml(tgt.base_address)}
                            </div>
                        </div>
                        <button class="btn btn-primary btn-sm gen-target-btn">
                            ⬇️ Generate Definition
                        </button>
                    `;
                    const btn = card.querySelector('.gen-target-btn');
                    if (btn) {
                        btn.addEventListener('click', async () => {
                            await generateSingleSunSpecTarget(tgt, signal);
                        });
                    }
                    sunspecTargetsList.appendChild(card);
                });
            }
        }

        if (data.success === true && data.should_generate === true && autoGenerate && Array.isArray(data.targets)) {
            void (async () => {
                for (const tgt of data.targets) {
                    if (signal?.aborted) break;
                    await generateSingleSunSpecTarget(tgt, signal);
                }
            })();
        }
    }

    async function generateSingleSunSpecTarget(tgt, signal) {
        if (signal.aborted) return;
        try {
            const rawPorts = Number(document.getElementById('sunspecStudioPortsInput')?.value || '0');
            if (!Number.isInteger(rawPorts) || rawPorts < 0 || rawPorts > 64) throw new Error('Invalid MPPT port count');
            const configuredPorts = Number.isFinite(rawPorts) && rawPorts > 0 ? rawPorts : 4;
            const modelIds = Array.isArray(tgt.model_ids) ? tgt.model_ids : [];
            const payload = {
                manufacturer: tgt.manufacturer,
                model: tgt.model_name,
                category: tgt.prefix === 'MET' ? 'Meter' : (tgt.prefix === 'BAT' ? 'Battery' : 'Inverter'),
                base_address: tgt.base_address,
                common_model_len: tgt.common_model_length,
                profile: tgt.profile,
                topology: tgt.topology,
                model_ids: modelIds,
                mppt_ports: (modelIds.includes(160) || modelIds.includes(714)) ? configuredPorts : 0
            };
            const res = await fetch('/api/sunspec/generate', {
                method: 'POST',
                signal,
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });
            if (!res.ok) {
                const errData = await res.json().catch(() => ({}));
                throw new Error(formatApiErrorDetail(errData.detail, `HTTP ${res.status}`));
            }
            const data = await res.json();
            if (signal.aborted) return;
            if (data.success !== true || !data.csv_content || !data.filename) throw new Error('No generated definition returned');
            triggerDownload(data.csv_content, data.filename);
            showToast(`Generated & downloaded ${data.filename} (${data.register_count} registers)`, 'success');
        } catch (err) {
            if (signal.aborted) return;
            showToast(`Generation failed: ${err.message}`, 'error');
        }
    }

    if (sunspecEvaluateBtn) {
        sunspecEvaluateBtn.addEventListener('click', () => runSunSpecEvaluation(false));
    }
    if (sunspecGenerateBtn) {
        sunspecGenerateBtn.addEventListener('click', () => runSunSpecEvaluation(true));
    }
