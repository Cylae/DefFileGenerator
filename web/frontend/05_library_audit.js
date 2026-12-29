    // =========================================================================
    // TAB 4: Production & Equipment Library
    // =========================================================================
    const libraryTableBody = document.getElementById('libraryTableBody');
    const libraryCountBadge = document.getElementById('libraryCountBadge');
    const librarySearchInput = document.getElementById('librarySearchInput');
    const sourceProductionBtn = document.getElementById('sourceProductionBtn');
    const sourceDefinitionsBtn = document.getElementById('sourceDefinitionsBtn');
    const categoryPills = document.getElementById('categoryPills');
    let libraryItems = [];

    function libraryFileUrl(filename, source, relativePath, inspect = false) {
        const params = new URLSearchParams();
        if (source) params.set('source', source);
        if (relativePath) params.set('relative_path', relativePath);
        const query = params.toString();
        const suffix = inspect === true
            ? '/inspect'
            : (typeof inspect === 'string' && inspect ? `/${inspect}` : '');
        return `/api/library/${encodeURIComponent(filename)}${suffix}${query ? `?${query}` : ''}`;
    }

    const sourceSupplementaryBtn = document.getElementById('sourceSupplementaryBtn');
    const libraryRequest = requestSlot();

    function filterLibrary() {
        const normalize = value => String(value ?? '').toLowerCase().replace(/[-_ ]+/g, ' ');
        const query = normalize(librarySearchInput?.value.trim());
        const visible = libraryItems.filter(item => !query ||
            [item.manufacturer, item.model, item.category, item.prefix, item.filename]
                .some(value => normalize(value).includes(query)));
        if (libraryCountBadge) {
            libraryCountBadge.textContent = visible.length === 1 ? '1 model' : `${visible.length} models`;
        }
        renderLibraryTable(visible);
    }

    async function loadLibrary(source = currentLibrarySource) {
        if (!libraryTableBody) return;
        const signal = libraryRequest.start();
        currentLibrarySource = source;
        libraryLoaded = false;
        libraryItems = [];
        libraryTableBody.innerHTML = '<tr><td colspan="7">Loading definitions…</td></tr>';
        if (libraryCountBadge) libraryCountBadge.textContent = 'Loading…';
        for (const [name, button] of [['production', sourceProductionBtn],
            ['definitions', sourceDefinitionsBtn], ['supplementary', sourceSupplementaryBtn]]) {
            if (!button) continue;
            button.className = `btn btn-sm ${source === name ? 'btn-primary' : 'btn-secondary'}`;
            button.setAttribute('aria-pressed', String(source === name));
        }
        try {
            const url = `/api/library?source=${encodeURIComponent(source)}&strict_source=true${currentCategoryFilter ? `&category=${encodeURIComponent(currentCategoryFilter)}` : ''}`;
            const response = await fetch(url, { signal });
            if (!response.ok) throw new Error(`HTTP ${response.status}`);
            const data = await response.json();
            if (signal.aborted) return;
            const items = Array.isArray(data) ? data : data.definitions;
            if (!Array.isArray(items)) throw new Error('Invalid catalog response');
            libraryItems = items;
            libraryLoaded = true;
            filterLibrary();
        } catch (err) {
            if (signal.aborted) return;
            if (libraryCountBadge) libraryCountBadge.textContent = 'Unavailable';
            libraryTableBody.innerHTML = `<tr><td colspan="7">Could not load catalog (${escapeHtml(err.message)}). Select a source to retry.</td></tr>`;
        }
    }

    function renderLibraryTable(items) {
        if (!libraryTableBody) return;
        libraryTableBody.innerHTML = '';
        if (items.length === 0) {
            libraryTableBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: var(--text-secondary);">No matching definitions found.</td></tr>`;
            return;
        }

        items.forEach(item => {
            const tr = document.createElement('tr');
            const sizeKb = item.size_kb != null ? item.size_kb : (item.size_bytes ? (item.size_bytes / 1024).toFixed(1) : '0.0');
            const regCount = item.registers ?? '-';
            const status = item.deployment_warning ? escapeHtml(item.deployment_warning)
                : item.pillars_valid === true ? '✓ 5 Pillars PASS'
                : item.pillars_valid === false ? '⚠ 5 Pillars Issues' : 'Not checked';
            const statusClass = !item.deployment_warning && item.pillars_valid === true ? 'badge-success' : 'badge-warning';
            tr.innerHTML = `
                <td><span class="badge badge-info">${escapeHtml(item.prefix || item.category || '')}</span></td>
                <td><strong>${escapeHtml(item.manufacturer || '')}</strong></td>
                <td><code>${escapeHtml(item.model || '')}</code></td>
                <td><span class="badge" style="background: rgba(255,255,255,0.08);">${escapeHtml(regCount)} regs</span></td>
                <td><span class="badge ${statusClass}" style="font-size: 0.72rem;">${status}</span></td>
                <td>${escapeHtml(sizeKb)} KB</td>
                <td>
                    <div style="display: flex; gap: 6px;">
                        <button class="btn btn-secondary btn-sm inspect-lib-btn" data-file="${escapeHtml(item.filename)}"
                            data-source="${escapeHtml(item.source || '')}" data-relative-path="${escapeHtml(item.relative_path || '')}">
                            👁️ Inspect
                        </button>
                        <a href="${escapeHtml(libraryFileUrl(item.filename, item.source, item.relative_path))}" class="btn btn-primary btn-sm" download>
                            ⬇️ CSV
                        </a>
                    </div>
                </td>
            `;
            libraryTableBody.appendChild(tr);
        });
    }

    if (sourceProductionBtn && sourceProductionBtn.addEventListener) {
        sourceProductionBtn.addEventListener('click', () => loadLibrary('production'));
    }
    if (sourceDefinitionsBtn && sourceDefinitionsBtn.addEventListener) {
        sourceDefinitionsBtn.addEventListener('click', () => loadLibrary('definitions'));
    }

    if (categoryPills && categoryPills.addEventListener) {
        categoryPills.addEventListener('click', (e) => {
            const btn = e.target.closest('.pill-btn');
            if (!btn) return;
            categoryPills.querySelectorAll('.pill-btn').forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            currentCategoryFilter = btn.getAttribute('data-cat') || '';
            loadLibrary(currentLibrarySource);
        });
    }

    sourceSupplementaryBtn?.addEventListener('click', () => loadLibrary('supplementary'));
    librarySearchInput?.addEventListener('input', () => {
        if (libraryLoaded) filterLibrary();
    });

    // =========================================================================
    // TAB 5: Immutable Audit Trail Viewer
    // =========================================================================
    const auditTrailBody = document.getElementById('auditTrailBody');
    const refreshAuditTrailBtn = document.getElementById('refreshAuditTrailBtn');
    const auditTrailSearchInput = document.getElementById('auditTrailSearchInput');
    let auditTrailItems = [];

    const trailRequest = requestSlot();
    async function loadAuditTrail() {
        if (!auditTrailBody) return;
        const signal = trailRequest.start();
        try {
            const response = await fetch('/api/audit-trail?limit=100', {signal});
            if (signal.aborted) return;
            if (!response.ok) {
                auditTrailBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: #ef4444;">Failed to load audit trail.</td></tr>`;
                return;
            }
            const events = await response.json();
            if (signal.aborted) return;
            auditTrailItems = events;
            auditTrailLoaded = true;
            renderAuditTrailTable(auditTrailItems);
        } catch (err) {
            if (signal.aborted) return;
            auditTrailBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: #ef4444;">Network error: ${escapeHtml(err.message)}</td></tr>`;
        }
    }

    function renderAuditTrailTable(items) {
        if (!auditTrailBody) return;
        auditTrailBody.innerHTML = '';
        if (!items || items.length === 0) {
            auditTrailBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: var(--text-secondary);">No audit events recorded.</td></tr>`;
            return;
        }

        items.forEach(ev => {
            const tr = document.createElement('tr');
            const ts = ev.timestamp ? ev.timestamp.replace('T', ' ').substring(0, 19) : '-';
            const defs = (ev.definitions || []).map(d => `<code>${escapeHtml(d)}</code>`).join('<br>');
            const statusClass = (ev.validation_status || '').includes('PASS') ? 'badge-success' : 'badge-error';

            tr.innerHTML = `
                <td style="white-space: nowrap; font-family: monospace; font-size: 0.8rem;">${escapeHtml(ts)}</td>
                <td><span class="badge badge-info">${escapeHtml(ev.action || '')}</span></td>
                <td><strong>${escapeHtml(ev.manufacturer || '')}</strong></td>
                <td>${escapeHtml(ev.equipment || '')}</td>
                <td>${defs || '-'}</td>
                <td><span class="badge ${statusClass}">${escapeHtml(ev.validation_status || 'DONE')}</span></td>
                <td style="max-width: 320px; font-size: 0.8rem; color: var(--text-secondary);">${escapeHtml(ev.details || '')}</td>
            `;
            auditTrailBody.appendChild(tr);
        });
    }

    if (refreshAuditTrailBtn && refreshAuditTrailBtn.addEventListener) {
        refreshAuditTrailBtn.addEventListener('click', () => loadAuditTrail());
    }

    if (auditTrailSearchInput && auditTrailSearchInput.addEventListener) {
        auditTrailSearchInput.addEventListener('input', () => {
            const q = auditTrailSearchInput.value.trim().toLowerCase();
            if (!q) {
                renderAuditTrailTable(auditTrailItems);
                return;
            }
            const filtered = auditTrailItems.filter(ev => {
                return (ev.action && ev.action.toLowerCase().includes(q)) ||
                    (ev.manufacturer && ev.manufacturer.toLowerCase().includes(q)) ||
                    (ev.equipment && ev.equipment.toLowerCase().includes(q)) ||
                    (ev.details && ev.details.toLowerCase().includes(q));
            });
            renderAuditTrailTable(filtered);
        });
    }

