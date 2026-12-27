    // =========================================================================
    // TAB: Virtual Modbus Lab (/api/lab/fault-modes, /api/lab/simulate)
    // =========================================================================
    const labSourceSelect = document.getElementById('labSourceSelect');
    const labFilenameInput = document.getElementById('labFilenameInput');
    const labCsvInput = document.getElementById('labCsvInput');
    const labUnitIdInput = document.getElementById('labUnitIdInput');
    const labMaxRegsInput = document.getElementById('labMaxRegsInput');
    const labVerifyIniCheck = document.getElementById('labVerifyIniCheck');
    const labFaultModeSelect = document.getElementById('labFaultModeSelect');
    const labFaultFcSelect = document.getElementById('labFaultFcSelect');
    const labFaultAddrInput = document.getElementById('labFaultAddrInput');
    const labFaultDelayInput = document.getElementById('labFaultDelayInput');
    const labRunBtn = document.getElementById('labRunBtn');
    const labResultsSection = document.getElementById('labResultsSection');
    const labStatusBadge = document.getElementById('labStatusBadge');
    const labEndpointBadge = document.getElementById('labEndpointBadge');
    const labSignalsBadge = document.getElementById('labSignalsBadge');
    const labFaultEventsList = document.getElementById('labFaultEventsList');
    const labMismatchesList = document.getElementById('labMismatchesList');
    const labSampleValuesBody = document.getElementById('labSampleValuesBody');
    const labRequest = requestSlot();

    async function initLabTab() {
        labLoaded = true;
        if (!labFaultModeSelect) return;
        try {
            const res = await fetch('/api/lab/fault-modes');
            if (!res.ok) return;
            const data = await res.json();
            const modes = data.modes || [];
            if (modes.length > 0) {
                labFaultModeSelect.innerHTML = '';
                modes.forEach(m => {
                    const opt = document.createElement('option');
                    opt.value = m.mode;
                    opt.textContent = m.exception_code
                        ? `${m.label} (${m.exception_code})`
                        : m.label;
                    opt.title = m.description || '';
                    labFaultModeSelect.appendChild(opt);
                });
            }
        } catch { }
    }

    if (labRunBtn && labRunBtn.addEventListener) {
        labRunBtn.addEventListener('click', async () => {
            labResultsSection?.classList.add('hidden');
            const filename = labFilenameInput ? labFilenameInput.value.trim() : '';
            const csvContent = labCsvInput ? labCsvInput.value.trim() : '';
            if (!filename && !csvContent) {
                showToast('Select a catalog definition or paste a WebdynSunPM CSV.', 'warning');
                return;
            }
            const faultMode = labFaultModeSelect ? labFaultModeSelect.value : 'none';
            const fcRaw = labFaultFcSelect ? labFaultFcSelect.value : '';
            const addrRaw = labFaultAddrInput ? labFaultAddrInput.value.trim() : '';
            const delayVal = Number(labFaultDelayInput ? labFaultDelayInput.value : 0.05);
            const unitId = Number(labUnitIdInput ? labUnitIdInput.value : 1);
            const maxRegs = Number(labMaxRegsInput ? labMaxRegsInput.value : 100);

            const payload = {
                source: labSourceSelect ? (labSourceSelect.value || 'production') : 'production',
                filename: filename || null,
                csv_content: csvContent || null,
                unit_id: Number.isInteger(unitId) ? unitId : 1,
                max_registers: Number.isInteger(maxRegs) ? maxRegs : 100,
                verify_ini: labVerifyIniCheck ? labVerifyIniCheck.checked : true,
                fault: {
                    mode: faultMode || 'none',
                    fc: fcRaw ? Number(fcRaw) : null,
                    address: addrRaw !== '' ? Number(addrRaw) : null,
                    delay_s: Number.isFinite(delayVal) ? delayVal : 0.05,
                },
            };

            const signal = labRequest.start();
            labRunBtn.disabled = true;
            labRunBtn.textContent = 'Simulating on 127.0.0.1...';
            try {
                const res = await fetch('/api/lab/simulate', {
                    method: 'POST',
                    signal,
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(payload),
                });
                if (!res.ok) {
                    const errData = await res.json().catch(() => ({}));
                    throw new Error(errorDetailText(errData.detail, `HTTP ${res.status}`));
                }
                const data = await res.json();
                if (signal.aborted) return;

                if (labStatusBadge) {
                    labStatusBadge.textContent = data.passed ? '✓ Loopback PASS' : `✗ Loopback FAIL (${data.fault_mode})`;
                    labStatusBadge.className = `badge ${data.passed ? 'badge-success' : 'badge-error'}`;
                }
                if (labEndpointBadge) {
                    labEndpointBadge.textContent = `${data.host}:${data.port} · Unit ${data.unit_id}`;
                }
                if (labSignalsBadge) {
                    labSignalsBadge.textContent = `CSV: ${data.csv_signals_verified} · INI: ${data.ini_signals_verified}`;
                }
                if (labFaultEventsList) {
                    const events = data.fault_events || [];
                    labFaultEventsList.innerHTML = events.length === 0
                        ? '<div class="audit-issue-card info"><span class="issue-level">LAB</span><span>No faults triggered during simulation.</span></div>'
                        : events.map(ev => `<div class="audit-issue-card warning"><span class="issue-level">${escapeHtml(ev.mode)}</span><span>FC${escapeHtml(ev.fc)} @ ${escapeHtml(ev.start_addr)} (count=${escapeHtml(ev.count)}, call #${escapeHtml(ev.call_num)})</span></div>`).join('');
                }
                if (labMismatchesList) {
                    const mismatches = data.mismatches || [];
                    labMismatchesList.innerHTML = mismatches.length === 0
                        ? ''
                        : mismatches.map(m => `<div class="audit-issue-card error"><span class="issue-level">MISMATCH</span><span>${escapeHtml(m)}</span></div>`).join('');
                }
                if (labSampleValuesBody) {
                    const samples = Object.entries(data.sample_values || {});
                    labSampleValuesBody.innerHTML = samples.length === 0
                        ? '<tr><td colspan="2" style="text-align:center;color:var(--text-secondary);">No sample decoded values (fault active or 0 numeric signals).</td></tr>'
                        : samples.map(([name, val]) => `<tr><td>${escapeHtml(name)}</td><td><code>${escapeHtml(val)}</code></td></tr>`).join('');
                }
                labResultsSection?.classList.remove('hidden');
                showToast(
                    data.passed ? 'Virtual Modbus loopback passed!' : 'Loopback detected faults or mismatches',
                    data.passed ? 'success' : 'warning'
                );
            } catch (err) {
                if (!signal.aborted) showToast(`Lab error: ${err.message}`, 'error');
            } finally {
                if (!signal.aborted) {
                    labRunBtn.disabled = false;
                    labRunBtn.textContent = t('labRunBtn', 'Run Loopback Verification');
                }
            }
        });
    }
