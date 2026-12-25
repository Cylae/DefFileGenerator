    // =========================================================================
    // MODULE: Versions & Commits (/api/versions)
    // =========================================================================
    const versionsTableBody = document.getElementById('versionsTableBody');
    const versionsCountBadge = document.getElementById('versionsCountBadge');
    const refreshVersionsBtn = document.getElementById('refreshVersionsBtn');
    const versionsSearchInput = document.getElementById('versionsSearchInput');

    const versionDetailSection = document.getElementById('versionDetailSection');
    const detailCommitHash = document.getElementById('detailCommitHash');
    const detailMetaSummary = document.getElementById('detailMetaSummary');
    const detailRestoreBtn = document.getElementById('detailRestoreBtn');
    const closeDetailBtn = document.getElementById('closeDetailBtn');

    const viewDiffTabBtn = document.getElementById('viewDiffTabBtn');
    const viewManifestTabBtn = document.getElementById('viewManifestTabBtn');
    const diffViewPane = document.getElementById('diffViewPane');
    const manifestViewPane = document.getElementById('manifestViewPane');

    const diffParentBadge = document.getElementById('diffParentBadge');
    const diffAddedBadge = document.getElementById('diffAddedBadge');
    const diffModifiedBadge = document.getElementById('diffModifiedBadge');
    const diffRemovedBadge = document.getElementById('diffRemovedBadge');
    const diffFileSelect = document.getElementById('diffFileSelect');
    const diffContainer = document.getElementById('diffContainer');

    const manifestFilesCount = document.getElementById('manifestFilesCount');
    const manifestFilterInput = document.getElementById('manifestFilterInput');
    const manifestTableBody = document.getElementById('manifestTableBody');

    // Restore modal elements
    const restoreModal = document.getElementById('restoreModal');
    const closeRestoreModalBtn = document.getElementById('closeRestoreModalBtn');
    const cancelRestoreBtn = document.getElementById('cancelRestoreBtn');
    const confirmRestoreBtn = document.getElementById('confirmRestoreBtn');
    const modalCommitId = document.getElementById('modalCommitId');
    const modalAuthor = document.getElementById('modalAuthor');
    const modalTimestamp = document.getElementById('modalTimestamp');
    const modalMessage = document.getElementById('modalMessage');
    const restoreTargetDir = document.getElementById('restoreTargetDir');
    const restoreSpecificFile = document.getElementById('restoreSpecificFile');
    const restorePreviewCountBadge = document.getElementById('restorePreviewCountBadge');
    const restorePreviewList = document.getElementById('restorePreviewList');

    let versionsList = [];
    let currentCommitData = null;
    let currentDiffData = null;
    let pendingRestoreCommit = null;

    const historyRequest = requestSlot();
    async function loadVersions() {
        const signal = historyRequest.start();
        if (!versionsTableBody) return;
        try {
            versionsTableBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: var(--text-secondary);">Loading commit history...</td></tr>`;
            const res = await fetch('/api/versions?limit=50', {signal});
            if (!res.ok) {
                throw new Error(`HTTP ${res.status}: ${res.statusText}`);
            }
            const snapshots = await res.json();
            if (signal.aborted) return;
            versionsList = snapshots;
            versionsLoaded = true;
            if (versionsCountBadge) {
                versionsCountBadge.textContent = `${versionsList.length} snapshot${versionsList.length === 1 ? '' : 's'}`;
            }
            renderVersionsTable(versionsList);
        } catch (err) {
            if (signal.aborted) return;
            versionsTableBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: #ef4444;">Error loading commits: ${escapeHtml(err.message)}</td></tr>`;
            showToast(`Commit history error: ${err.message}`, 'error');
        }
    }

    function renderVersionsTable(commits) {
        if (!versionsTableBody) return;
        versionsTableBody.innerHTML = '';
        if (!commits || commits.length === 0) {
            versionsTableBody.innerHTML = `<tr><td colspan="7" style="text-align: center; color: var(--text-secondary);">No commits recorded in definitions_history.</td></tr>`;
            return;
        }

        commits.forEach(commit => {
            const tr = document.createElement('tr');
            const shortId = (commit.commit_id || '').substring(0, 10);
            const ts = (commit.timestamp || '').replace('T', ' ').substring(0, 19);
            const tagsHtml = (commit.tags || []).map(t => `<span class="tag-pill">🏷️ ${escapeHtml(t)}</span>`).join('') || '<span style="color: var(--text-secondary);">-</span>';
            const fileCount = escapeHtml(commit.files_count ?? 0);
            const regCountHtml = commit.total_registers != null
                ? `<span class="badge" style="background: rgba(255,255,255,0.08);">${escapeHtml(commit.total_registers)} regs</span>`
                : (commit.changes ? `<span class="badge" style="background: rgba(255,255,255,0.08);">+${escapeHtml(commit.changes.added || 0)} ~${escapeHtml(commit.changes.modified || 0)} -${escapeHtml(commit.changes.deleted || 0)}</span>` : '');

            tr.innerHTML = `
                <td><code style="color: var(--accent); cursor: pointer;" title="Inspect this commit">${escapeHtml(shortId)}</code></td>
                <td style="white-space: nowrap; font-size: 0.8rem; font-family: monospace;">${escapeHtml(ts)}</td>
                <td><strong>${escapeHtml(commit.author || 'Unknown')}</strong></td>
                <td>${escapeHtml(commit.message || 'No message')}</td>
                <td><span class="badge badge-info">${fileCount} files</span> ${regCountHtml}</td>
                <td>${tagsHtml}</td>
                <td style="text-align: right; white-space: nowrap;">
                    <button class="btn btn-secondary btn-sm btn-inspect" data-id="${escapeHtml(commit.commit_id)}">🔍 Diff & Details</button>
                    <button class="btn btn-primary btn-sm btn-restore" data-id="${escapeHtml(commit.commit_id)}">🔄 Restore</button>
                </td>
            `;

            const codeEl = tr.querySelector('code');
            if (codeEl) codeEl.addEventListener('click', () => inspectCommit(commit.commit_id));
            const inspectBtn = tr.querySelector('.btn-inspect');
            if (inspectBtn) inspectBtn.addEventListener('click', () => inspectCommit(commit.commit_id));
            const restoreBtn = tr.querySelector('.btn-restore');
            if (restoreBtn) restoreBtn.addEventListener('click', () => openRestoreModal(commit));
            versionsTableBody.appendChild(tr);
        });
    }

    const commitRequest = requestSlot();
    async function inspectCommit(commitId) {
        if (!versionDetailSection) return;
        const signal = commitRequest.start();
        currentCommitData = null;
        currentDiffData = null;
        if (detailRestoreBtn) detailRestoreBtn.disabled = true;
        if (diffContainer) diffContainer.textContent = '';
        if (manifestTableBody) manifestTableBody.textContent = '';
        if (diffFileSelect) diffFileSelect.innerHTML = '';
        try {
            showToast(`Loading commit ${commitId.substring(0, 8)}...`, 'info');
            versionDetailSection.classList.remove('hidden');
            if (detailCommitHash) detailCommitHash.textContent = commitId.substring(0, 12);
            if (detailMetaSummary) detailMetaSummary.innerHTML = 'Loading metadata and diff...';

            const [commitRes, diffRes] = await Promise.all([
                fetch(`/api/versions/${encodeURIComponent(commitId)}`, {signal}),
                fetch(`/api/versions/${encodeURIComponent(commitId)}/diff`, {signal})
            ]);

            if (!commitRes.ok) throw new Error(`Failed to load commit: ${commitRes.status}`);
            if (!diffRes.ok) throw new Error(`Failed to load differences: ${diffRes.status}`);
            const [commit, diff] = await Promise.all([commitRes.json(), diffRes.json()]);
            if (signal.aborted) return;
            if (commit.commit_id !== commitId) throw new Error('Snapshot identity mismatch');
            currentCommitData = commit;
            currentDiffData = diff;
            if (detailRestoreBtn) detailRestoreBtn.disabled = false;

            const ts = (currentCommitData.timestamp || '').replace('T', ' ').substring(0, 19);
            const parentShort = currentCommitData.parent_id ? currentCommitData.parent_id.substring(0, 10) : 'none (initial)';
            if (detailMetaSummary) {
                detailMetaSummary.innerHTML = `
                    <strong>Author:</strong> ${escapeHtml(currentCommitData.author)} | 
                    <strong>Date:</strong> ${escapeHtml(ts)} UTC | 
                    <strong>Parent:</strong> <code>${escapeHtml(parentShort)}</code> | 
                    <strong>Message:</strong> <em>${escapeHtml(currentCommitData.message)}</em>
                `;
            }

            // Populate diff files dropdown
            if (diffFileSelect) {
                diffFileSelect.innerHTML = `<option value="">All modified files</option>`;
                if (currentDiffData) {
                    const allDiffFiles = [
                        ...(currentDiffData.added_files || []),
                        ...(currentDiffData.modified_files || []),
                        ...(currentDiffData.removed_files || [])
                    ].sort();
                    allDiffFiles.forEach(f => {
                        const opt = document.createElement('option');
                        opt.value = f;
                        opt.textContent = f;
                        diffFileSelect.appendChild(opt);
                    });
                }
            }

            renderCommitDiff(currentDiffData, diffFileSelect ? diffFileSelect.value : '');
            renderCommitManifest(currentCommitData.manifest || {});

            versionDetailSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
        } catch (err) {
            if (signal.aborted) return;
            showToast(`Inspection error: ${err.message}`, 'error');
            if (detailMetaSummary) detailMetaSummary.innerHTML = `<span style="color: #ef4444;">Error: ${escapeHtml(err.message)}</span>`;
        }
    }

    function renderCommitDiff(diff, filterFile = '') {
        if (!diffContainer) return;
        diffContainer.innerHTML = '';

        if (!diff) {
            diffContainer.innerHTML = `<div style="text-align: center; color: var(--text-secondary); padding: 20px;">No diff data available.</div>`;
            return;
        }

        const addedFiles = diff.added_files || [];
        const modifiedFiles = diff.modified_files || [];
        const removedFiles = diff.removed_files || [];

        if (diffAddedBadge) diffAddedBadge.textContent = `+${addedFiles.length} added`;
        if (diffModifiedBadge) diffModifiedBadge.textContent = `~${modifiedFiles.length} modified`;
        if (diffRemovedBadge) diffRemovedBadge.textContent = `-${removedFiles.length} removed`;
        if (diffParentBadge) {
            diffParentBadge.textContent = diff.commit_b ? `Diff vs ${diff.commit_b.substring(0, 8)}` : `Initial Snapshot`;
        }

        if (addedFiles.length === 0 && modifiedFiles.length === 0 && removedFiles.length === 0) {
            diffContainer.innerHTML = `<div style="text-align: center; color: #10b981; padding: 20px; background: rgba(16,185,129,0.08); border-radius: 8px;">No file or register differences detected relative to parent.</div>`;
            return;
        }

        // Render added files
        addedFiles.filter(f => !filterFile || f === filterFile).forEach(fn => {
            const card = document.createElement('div');
            card.className = 'diff-file-card';
            card.innerHTML = `
                <div class="diff-file-header diff-row-added">
                    <span style="display: flex; align-items: center; gap: 8px;">
                        <span class="diff-badge-add">+ ADDED</span>
                        <code>${escapeHtml(fn)}</code>
                    </span>
                    <span style="font-size: 0.8rem; color: #34d399;">New certified definition file</span>
                </div>
            `;
            diffContainer.appendChild(card);
        });

        // Render removed files
        removedFiles.filter(f => !filterFile || f === filterFile).forEach(fn => {
            const card = document.createElement('div');
            card.className = 'diff-file-card';
            card.innerHTML = `
                <div class="diff-file-header diff-row-removed">
                    <span style="display: flex; align-items: center; gap: 8px;">
                        <span class="diff-badge-del">- REMOVED</span>
                        <code>${escapeHtml(fn)}</code>
                    </span>
                    <span style="font-size: 0.8rem; color: #f87171;">File removed or archived</span>
                </div>
            `;
            diffContainer.appendChild(card);
        });

        // Render modified files with detailed register diffs
        const fileDiffs = diff.file_diffs || {};
        modifiedFiles.filter(f => !filterFile || f === filterFile).forEach(fn => {
            const fd = fileDiffs[fn];
            const card = document.createElement('div');
            card.className = 'diff-file-card';

            const addCount = fd ? (fd.added_registers_count || 0) : 0;
            const delCount = fd ? (fd.removed_registers_count || 0) : 0;
            const modCount = fd ? (fd.modified_registers_count || 0) : 0;

            let bodyHtml = '';
            if (fd) {
                let parts = [];
                if (fd.header_changed) {
                    parts.push(`<div style="padding: 8px 14px; background: rgba(245,158,11,0.1); color: #fbbf24; font-size: 0.8rem; border-bottom: 1px solid var(--border);">⚠️ CSV header changed: <code>${escapeHtml(fd.old_header)}</code> ➔ <code>${escapeHtml(fd.new_header)}</code></div>`);
                }

                if (addCount > 0 && fd.added_addresses && fd.added_addresses.length) {
                    const addPills = fd.added_addresses.map(a => `<span class="diff-badge-add">+${escapeHtml(a)}</span>`).join(' ');
                    parts.push(`<div style="padding: 8px 14px; font-size: 0.8rem;"><strong>Registers added:</strong> ${addPills}</div>`);
                }

                if (delCount > 0 && fd.removed_addresses && fd.removed_addresses.length) {
                    const delPills = fd.removed_addresses.map(a => `<span class="diff-badge-del">-${escapeHtml(a)}</span>`).join(' ');
                    parts.push(`<div style="padding: 8px 14px; font-size: 0.8rem;"><strong>Registers removed:</strong> ${delPills}</div>`);
                }

                if (modCount > 0 && fd.modified_registers && fd.modified_registers.length) {
                    let regRows = '';
                    fd.modified_registers.forEach(m => {
                        const changes = m.changes || {};
                        const pills = Object.entries(changes).map(([k, [oldVal, newVal]]) => {
                            const oldText = (oldVal === null || oldVal === undefined || oldVal === '') ? 'empty' : oldVal;
                            const newText = (newVal === null || newVal === undefined || newVal === '') ? 'empty' : newVal;
                            return `<span class="diff-field-pill">${escapeHtml(k)}: <span class="val-old">${escapeHtml(oldText)}</span> ➔ <span class="val-new">${escapeHtml(newText)}</span></span>`;
                        }).join(' ');

                        regRows += `
                            <tr class="diff-row-modified">
                                <td style="width: 80px; font-family: monospace; font-weight: 600;">${escapeHtml(m.address)}</td>
                                <td style="font-weight: 500;">${escapeHtml(m.name || '')}</td>
                                <td>${pills}</td>
                            </tr>
                        `;
                    });

                    parts.push(`
                        <div class="table-wrapper" style="max-height: 250px; border-left: none; border-right: none; border-bottom: none;">
                            <table>
                                <thead>
                                    <tr>
                                        <th>Address</th>
                                        <th>Name</th>
                                        <th>Detected Modifications</th>
                                    </tr>
                                </thead>
                                <tbody>${regRows}</tbody>
                            </table>
                        </div>
                    `);
                }

                bodyHtml = parts.join('');
            }

            card.innerHTML = `
                <div class="diff-file-header diff-row-modified">
                    <span style="display: flex; align-items: center; gap: 8px;">
                        <span class="diff-badge-mod">~ MODIFIED</span>
                        <code>${escapeHtml(fn)}</code>
                    </span>
                    <span style="font-size: 0.8rem; display: flex; gap: 6px;">
                        <span class="badge badge-success">+${Number(addCount) || 0}</span>
                        <span class="badge badge-warning">~${Number(modCount) || 0}</span>
                        <span class="badge badge-error">-${Number(delCount) || 0}</span>
                    </span>
                </div>
                ${bodyHtml}
            `;
            diffContainer.appendChild(card);
        });
    }

    function renderCommitManifest(manifest) {
        if (!manifestTableBody) return;
        manifestTableBody.innerHTML = '';
        const files = Object.values(manifest || {});
        if (manifestFilesCount) manifestFilesCount.textContent = files.length;

        if (files.length === 0) {
            manifestTableBody.innerHTML = `<tr><td colspan="8" style="text-align: center; color: var(--text-secondary);">No files in this manifest.</td></tr>`;
            return;
        }

        files.forEach(f => {
            const tr = document.createElement('tr');
            const shortSha = (f.sha256 || '').substring(0, 8);
            const sizeKb = ((f.size_bytes || 0) / 1024).toFixed(1);

            tr.innerHTML = `
                <td><code>${escapeHtml(f.file_name)}</code></td>
                <td><span class="badge badge-info">${escapeHtml(f.category || 'OTH')}</span></td>
                <td><strong>${escapeHtml(f.manufacturer || '-')}</strong></td>
                <td>${escapeHtml(f.model || '-')}</td>
                <td>${escapeHtml(f.register_count ?? 0)}</td>
                <td>${escapeHtml(f.tag_count ?? 0)}</td>
                <td style="font-size: 0.8rem; color: var(--text-secondary);">${sizeKb} KB</td>
                <td><code style="font-size: 0.75rem;">${escapeHtml(shortSha)}</code></td>
            `;
            manifestTableBody.appendChild(tr);
        });
    }

    if (viewDiffTabBtn && viewManifestTabBtn && diffViewPane && manifestViewPane) {
        viewDiffTabBtn.addEventListener('click', () => {
            viewDiffTabBtn.classList.add('active');
            viewManifestTabBtn.classList.remove('active');
            diffViewPane.classList.remove('hidden');
            manifestViewPane.classList.add('hidden');
        });
        viewManifestTabBtn.addEventListener('click', () => {
            viewManifestTabBtn.classList.add('active');
            viewDiffTabBtn.classList.remove('active');
            manifestViewPane.classList.remove('hidden');
            diffViewPane.classList.add('hidden');
        });
    }

    if (diffFileSelect) {
        diffFileSelect.addEventListener('change', () => {
            if (currentDiffData) {
                renderCommitDiff(currentDiffData, diffFileSelect.value);
            }
        });
    }

    if (closeDetailBtn && versionDetailSection) {
        closeDetailBtn.addEventListener('click', () => {
            commitRequest.cancel();
            currentCommitData = null;
            versionDetailSection.classList.add('hidden');
        });
    }

    if (refreshVersionsBtn) {
        refreshVersionsBtn.addEventListener('click', () => loadVersions());
    }

    if (versionsSearchInput) {
        versionsSearchInput.addEventListener('input', () => {
            const q = versionsSearchInput.value.trim().toLowerCase();
            if (!q) {
                renderVersionsTable(versionsList);
                return;
            }
            const filtered = versionsList.filter(c => {
                const tagsStr = (c.tags || []).join(' ').toLowerCase();
                return (c.commit_id && c.commit_id.toLowerCase().includes(q)) ||
                    (c.message && c.message.toLowerCase().includes(q)) ||
                    (c.author && c.author.toLowerCase().includes(q)) ||
                    tagsStr.includes(q);
            });
            renderVersionsTable(filtered);
        });
    }

    if (manifestFilterInput && manifestTableBody) {
        setupTableFilter(manifestFilterInput, manifestTableBody);
    }

    // Modal restore helpers
    let restoring = false;
    function openRestoreModal(commit) {
        if (!restoreModal || restoring) return;
        if (restoreSpecificFile) restoreSpecificFile.value = '';
        if (restoreTargetDir) restoreTargetDir.value = 'restored_definitions';
        pendingRestoreCommit = commit;
        if (modalCommitId) modalCommitId.textContent = commit.commit_id;
        if (modalAuthor) modalAuthor.textContent = commit.author || 'Unknown';
        if (modalTimestamp) modalTimestamp.textContent = (commit.timestamp || '').replace('T', ' ').substring(0, 19);
        if (modalMessage) modalMessage.textContent = commit.message || 'No message';

        if (restorePreviewList) {
            const files = Object.keys(commit.manifest || {});
            const total = Number(files.length || commit.files_count || 0) || 0;
            const totalStr = escapeHtml(String(total));
            if (restorePreviewCountBadge) restorePreviewCountBadge.textContent = `${total} files`;
            if (files.length > 0) {
                const sample = files.slice(0, 15).map(f => `• ${escapeHtml(f)}`).join('<br>');
                const extra = files.length > 15 ? `<br><em>... and ${files.length - 15} other files</em>` : '';
                restorePreviewList.innerHTML = `${sample}${extra}`;
            } else {
                restorePreviewList.innerHTML = `<em>This snapshot will restore ${totalStr} certified definition files.</em>`;
            }
        }

        restoreModal.classList.remove('hidden');
        restoreTargetDir?.focus?.();
    }

    function closeRestoreModal() {
        if (restoring) return;
        if (restoreModal) restoreModal.classList.add('hidden');
        pendingRestoreCommit = null;
    }

    restoreModal?.addEventListener('keydown', event => {
        if (event.key === 'Escape') closeRestoreModal();
    });
    if (closeRestoreModalBtn) closeRestoreModalBtn.addEventListener('click', closeRestoreModal);
    if (cancelRestoreBtn) cancelRestoreBtn.addEventListener('click', closeRestoreModal);
    if (detailRestoreBtn) {
        detailRestoreBtn.addEventListener('click', () => {
            if (currentCommitData) openRestoreModal(currentCommitData);
        });
    }

    if (confirmRestoreBtn) {
        confirmRestoreBtn.addEventListener('click', async () => {
            if (!pendingRestoreCommit || restoring) return;
            const targetDir = restoreTargetDir?.value.trim();
            if (!targetDir) {
                showToast('Choose a destination directory before restoring.', 'error');
                return;
            }
            const commitId = pendingRestoreCommit.commit_id;
            const fileName = restoreSpecificFile && restoreSpecificFile.value.trim() ? restoreSpecificFile.value.trim() : null;

            const restoreControls = [confirmRestoreBtn, closeRestoreModalBtn, cancelRestoreBtn, restoreTargetDir, restoreSpecificFile].filter(Boolean);
            restoring = true;
            restoreControls.forEach(control => { control.disabled = true; });
            confirmRestoreBtn.textContent = 'Restoring in progress...';

            try {
                const res = await fetch('/api/versions/restore', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        commit_id: commitId,
                        target_dir: targetDir,
                        file_name: fileName
                    })
                });

                if (!res.ok) {
                    const errData = await res.json().catch(() => ({}));
                    throw new Error(formatApiErrorDetail(errData.detail, `HTTP Error ${res.status}`));
                }

                const data = await res.json();
                if (!data.success || data.commit_id !== commitId || data.target_dir !== targetDir ||
                    !Number.isSafeInteger(data.restored_count) || data.restored_count < 1) {
                    throw new Error('Could not confirm the restored files. Check the destination before retrying.');
                }
                restoring = false;
                showToast(`Restore successful! ${data.restored_count} file(s) restored into ${data.target_dir}.`, 'success');
                closeRestoreModal();

                // Refresh library if open
                if (libraryLoaded && typeof loadLibrary === 'function') {
                    loadLibrary(currentLibrarySource);
                }
            } catch (err) {
                showToast(`Restore failed: ${err.message}`, 'error');
            } finally {
                restoring = false;
                restoreControls.forEach(control => { control.disabled = false; });
                confirmRestoreBtn.textContent = 'Confirm Restore';
            }
        });
    }

    // =========================================================================
    // MODULE: Duplicates & Quality (/api/duplicates)
    // =========================================================================
    const dupPathInput = document.getElementById('dupPathInput');
    const scanDuplicatesBtn = document.getElementById('scanDuplicatesBtn');
    const dupGlobalStatusBadge = document.getElementById('dupGlobalStatusBadge');
    const dupSearchInput = document.getElementById('dupSearchInput');

    const kpiScannedFiles = document.getElementById('kpiScannedFiles');
    const kpiTotalDuplicates = document.getElementById('kpiTotalDuplicates');
    const kpiCategoryConflicts = document.getElementById('kpiCategoryConflicts');
    const kpiAliasSynonyms = document.getElementById('kpiAliasSynonyms');
    const kpiHardwareFamilies = document.getElementById('kpiHardwareFamilies');

    const badgeCategoryConflictCount = document.getElementById('badgeCategoryConflictCount');
    const badgeAliasCount = document.getElementById('badgeAliasCount');
    const badgeHardwareFamilyCount = document.getElementById('badgeHardwareFamilyCount');

    const categoryConflictBody = document.getElementById('categoryConflictBody');
    const aliasBody = document.getElementById('aliasBody');
    const hardwareFamilyBody = document.getElementById('hardwareFamilyBody');

    let duplicatesReport = null;
    const duplicateRequest = requestSlot();

    async function loadDuplicates(path = 'production') {
        if (!categoryConflictBody) return;
        const signal = duplicateRequest.start();
        try {
            if (scanDuplicatesBtn) {
                scanDuplicatesBtn.disabled = true;
                scanDuplicatesBtn.textContent = '⏳ Scanning...';
            }
            if (dupGlobalStatusBadge) {
                dupGlobalStatusBadge.className = 'badge badge-info';
                dupGlobalStatusBadge.textContent = 'Scanning in progress...';
            }

            const target = path || (dupPathInput ? dupPathInput.value.trim() : 'production') || 'production';
            const res = await fetch(`/api/duplicates?path=${encodeURIComponent(target)}`, {signal});
            if (!res.ok) {
                const errData = await res.json().catch(() => ({}));
                throw new Error(errorDetailText(errData.detail, `HTTP ${res.status}`));
            }

            const report = await res.json();
            if (signal.aborted) return;
            duplicatesReport = report;
            duplicatesLoaded = true;
            renderDuplicates(duplicatesReport);
        } catch (err) {
            if (signal.aborted) return;
            duplicatesLoaded = false;
            duplicatesReport = null;
            showToast(`Error scanning duplicates: ${err.message}`, 'error');
            if (dupGlobalStatusBadge) {
                dupGlobalStatusBadge.className = 'badge badge-error';
                dupGlobalStatusBadge.textContent = 'Scan failed';
            }
        } finally {
            if (!signal.aborted && scanDuplicatesBtn) {
                scanDuplicatesBtn.disabled = false;
                scanDuplicatesBtn.textContent = '🔄 Scan Duplicates';
            }
        }
    }

    function renderDuplicates(report) {
        if (!report) return;

        // KPIs
        const scanned = report.total_files_scanned ?? 0;
        const totalDupes = report.total_duplicate_files ?? 0;
        const exactHashClusters = report.exact_hash_clusters || [];
        const catClusters = report.category_conflict_clusters || [];
        const aliasClusters = report.alias_clusters || [];
        const bodyClusters = report.exact_body_clusters || [];

        if (kpiScannedFiles) kpiScannedFiles.textContent = scanned;
        if (kpiTotalDuplicates) kpiTotalDuplicates.textContent = totalDupes;
        if (kpiCategoryConflicts) kpiCategoryConflicts.textContent = catClusters.length;
        if (kpiAliasSynonyms) kpiAliasSynonyms.textContent = aliasClusters.length;
        if (kpiHardwareFamilies) kpiHardwareFamilies.textContent = bodyClusters.length;

        if (badgeCategoryConflictCount) {
            badgeCategoryConflictCount.textContent = `${catClusters.length} conflict${catClusters.length === 1 ? '' : 's'}`;
            badgeCategoryConflictCount.className = `badge ${catClusters.length > 0 ? 'badge-error' : 'badge-success'}`;
        }
        if (badgeAliasCount) {
            badgeAliasCount.textContent = `${aliasClusters.length} alias${aliasClusters.length === 1 ? '' : 'es'}`;
            badgeAliasCount.className = `badge ${aliasClusters.length > 0 ? 'badge-warning' : 'badge-success'}`;
        }
        if (badgeHardwareFamilyCount) {
            badgeHardwareFamilyCount.textContent = `${bodyClusters.length} famil${bodyClusters.length === 1 ? 'y' : 'ies'}`;
            badgeHardwareFamilyCount.className = 'badge badge-success';
        }

        if (dupGlobalStatusBadge) {
            const totalIssueClusters = exactHashClusters.length + catClusters.length + aliasClusters.length;
            if (scanned === 0) {
                dupGlobalStatusBadge.className = 'badge badge-warning';
                dupGlobalStatusBadge.textContent = 'No files scanned';
            } else if (exactHashClusters.length === 0 && catClusters.length === 0 && aliasClusters.length === 0) {
                dupGlobalStatusBadge.className = 'badge badge-success';
                dupGlobalStatusBadge.textContent = '✅ Compliant (0 OTH_ conflicts)';
            } else {
                dupGlobalStatusBadge.className = 'badge badge-warning';
                dupGlobalStatusBadge.textContent = `⚠️ ${totalDupes || totalIssueClusters} Duplicates Detected`;
            }
        }

        if (!scanned) {
            for (const body of [categoryConflictBody, aliasBody, hardwareFamilyBody]) {
                if (body) body.innerHTML = '<tr><td colspan="5">No files to compare in this directory.</td></tr>';
            }
            return;
        }
        renderCategoryConflicts(catClusters, exactHashClusters);
        renderAliasClusters(aliasClusters);
        renderHardwareFamilies(bodyClusters);
    }

    function renderCategoryConflicts(clusters, exactHashClusters = []) {
        if (!categoryConflictBody) return;
        categoryConflictBody.innerHTML = '';
        if (clusters.length === 0 && exactHashClusters.length === 0) {
            categoryConflictBody.innerHTML = `<tr><td colspan="5" style="text-align: center; color: #10b981; padding: 16px;">✅ No OTH_ category conflicts detected. All definition files are typed according to the 5 Pillars.</td></tr>`;
            return;
        }

        exactHashClusters.forEach(c => {
            const tr = document.createElement('tr');
            const dupes = (c.duplicate_files || []).map(d => `<code style="color: #f87171;">${escapeHtml(d)}</code>`).join('<br>');
            const model = (c.models && c.models.length) ? c.models[0] : '-';

            tr.innerHTML = `
                <td><code style="color: #34d399; font-weight: 600;">${escapeHtml(c.canonical_file)}</code></td>
                <td>${dupes}</td>
                <td><strong>${escapeHtml(model)}</strong></td>
                <td><span class="badge badge-info">${escapeHtml(c.register_count ?? 0)} regs</span></td>
                <td><span class="badge badge-error">Exact SHA-256 Duplicate</span></td>
            `;
            categoryConflictBody.appendChild(tr);
        });

        clusters.forEach(c => {
            const tr = document.createElement('tr');
            const dupes = (c.duplicate_files || []).map(d => `<code style="color: #f87171;">${escapeHtml(d)}</code>`).join('<br>');
            const model = (c.models && c.models.length) ? c.models[0] : '-';

            tr.innerHTML = `
                <td><code style="color: #34d399; font-weight: 600;">${escapeHtml(c.canonical_file)}</code></td>
                <td>${dupes}</td>
                <td><strong>${escapeHtml(model)}</strong></td>
                <td><span class="badge badge-info">${escapeHtml(c.register_count ?? 0)} regs</span></td>
                <td><span class="badge badge-error">Delete redundant OTH_</span></td>
            `;
            categoryConflictBody.appendChild(tr);
        });
    }

    function renderAliasClusters(clusters) {
        if (!aliasBody) return;
        aliasBody.innerHTML = '';
        if (clusters.length === 0) {
            aliasBody.innerHTML = `<tr><td colspan="5" style="text-align: center; color: #10b981; padding: 16px;">✅ No unresolved aliases detected in the catalog.</td></tr>`;
            return;
        }

        clusters.forEach(c => {
            const tr = document.createElement('tr');
            const dupes = (c.duplicate_files || []).map(d => `<code style="color: #fbbf24;">${escapeHtml(d)}</code>`).join('<br>');

            tr.innerHTML = `
                <td><code style="color: #38bdf8; font-weight: 600;">${escapeHtml(c.canonical_file)}</code></td>
                <td>${dupes}</td>
                <td style="font-size: 0.85rem; color: var(--text-secondary);">${escapeHtml(c.description || 'Naming variant')}</td>
                <td><span class="badge badge-info">${escapeHtml(c.register_count ?? 0)} regs</span></td>
                <td><span class="badge badge-warning">Register in alias catalog</span></td>
            `;
            aliasBody.appendChild(tr);
        });
    }

    function renderHardwareFamilies(clusters) {
        if (!hardwareFamilyBody) return;
        hardwareFamilyBody.innerHTML = '';
        if (clusters.length === 0) {
            hardwareFamilyBody.innerHTML = `<tr><td colspan="5" style="text-align: center; color: var(--text-secondary); padding: 16px;">No multi-model families recorded.</td></tr>`;
            return;
        }

        clusters.forEach(c => {
            const tr = document.createElement('tr');
            const models = (c.models || []).map(m => `<span class="model-pill">${escapeHtml(m)}</span>`).join(' ') || '-';
            const dupes = (c.duplicate_files || []).map(d => `<code>${escapeHtml(d)}</code>`).join('<br>') || '-';

            tr.innerHTML = `
                <td><code style="color: #10b981; font-weight: 600;">${escapeHtml(c.canonical_file)}</code></td>
                <td style="max-width: 320px;">${models}</td>
                <td>${dupes}</td>
                <td><span class="badge badge-info">${escapeHtml(c.register_count ?? 0)} regs</span></td>
                <td><span class="badge badge-success">Valid Hardware Family</span></td>
            `;
            hardwareFamilyBody.appendChild(tr);
        });
    }

    if (scanDuplicatesBtn) {
        scanDuplicatesBtn.addEventListener('click', () => {
            const p = dupPathInput ? dupPathInput.value.trim() : 'production';
            loadDuplicates(p);
        });
    }

    if (dupSearchInput) {
        dupSearchInput.addEventListener('input', () => {
            const q = dupSearchInput.value.trim().toLowerCase();
            const filterTable = (tbody) => {
                if (!tbody) return;
                const rows = tbody.children || [];
                for (let i = 0; i < rows.length; i++) {
                    const row = rows[i];
                    if (!row) continue;
                    const text = (row.textContent || '').toLowerCase();
                    row.style.display = (!q || text.includes(q)) ? '' : 'none';
                }
            };
            filterTable(categoryConflictBody);
            filterTable(aliasBody);
            filterTable(hardwareFamilyBody);
        });
    }

    // =========================================================================
    // Side-by-Side Definition Diff Workbench (/api/catalog/diff)
    // =========================================================================
    const diffLeftSourceSelect = document.getElementById('diffLeftSourceSelect');
    const diffLeftFilenameInput = document.getElementById('diffLeftFilenameInput');
    const diffLeftCsvInput = document.getElementById('diffLeftCsvInput');
    const diffRightSourceSelect = document.getElementById('diffRightSourceSelect');
    const diffRightFilenameInput = document.getElementById('diffRightFilenameInput');
    const diffRightCsvInput = document.getElementById('diffRightCsvInput');
    const diffCompareBtn = document.getElementById('diffCompareBtn');
    const diffWorkbenchResults = document.getElementById('diffWorkbenchResults');
    const diffWorkbenchSummary = document.getElementById('diffWorkbenchSummary');
    const diffWorkbenchTableBody = document.getElementById('diffWorkbenchTableBody');
    const diffWorkbenchRequest = requestSlot();

    if (diffCompareBtn && diffCompareBtn.addEventListener) {
        diffCompareBtn.addEventListener('click', async () => {
            const payload = {
                left_source: diffLeftSourceSelect ? (diffLeftSourceSelect.value || null) : 'production',
                left_filename: diffLeftFilenameInput ? (diffLeftFilenameInput.value.trim() || null) : null,
                left_csv: diffLeftCsvInput ? (diffLeftCsvInput.value.trim() || null) : null,
                right_source: diffRightSourceSelect ? (diffRightSourceSelect.value || null) : 'production',
                right_filename: diffRightFilenameInput ? (diffRightFilenameInput.value.trim() || null) : null,
                right_csv: diffRightCsvInput ? (diffRightCsvInput.value.trim() || null) : null,
            };
            if (!payload.left_filename && !payload.left_csv) {
                showToast('Specify a left catalog filename or paste left CSV.', 'warning');
                return;
            }
            if (!payload.right_filename && !payload.right_csv) {
                showToast('Specify a right catalog filename or paste right CSV.', 'warning');
                return;
            }
            const signal = diffWorkbenchRequest.start();
            diffCompareBtn.disabled = true;
            diffCompareBtn.textContent = 'Comparing...';
            try {
                const res = await fetch('/api/catalog/diff', {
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

                if (diffWorkbenchSummary) {
                    const s = data.summary || {};
                    diffWorkbenchSummary.innerHTML = `
                        <span class="badge badge-info">${escapeHtml(data.left_label)} (${escapeHtml(s.left_count ?? 0)}) vs ${escapeHtml(data.right_label)} (${escapeHtml(s.right_count ?? 0)})</span>
                        <span class="badge badge-success">+${escapeHtml(s.added ?? 0)} added</span>
                        <span class="badge badge-warning">~${escapeHtml(s.modified ?? 0)} modified</span>
                        <span class="badge badge-error">-${escapeHtml(s.removed ?? 0)} removed</span>
                        <span class="badge">=${escapeHtml(s.unchanged ?? 0)} unchanged</span>
                    `;
                }
                if (diffWorkbenchTableBody) {
                    diffWorkbenchTableBody.innerHTML = '';
                    const lines = data.line_diff || [];
                    if (lines.length === 0) {
                        diffWorkbenchTableBody.innerHTML = '<tr><td colspan="5" style="text-align:center;color:var(--text-secondary);">No register rows to compare.</td></tr>';
                    } else {
                        lines.slice(0, 500).forEach(item => {
                            const tr = document.createElement('tr');
                            const st = item.status || 'equal';
                            tr.className = st === 'added'
                                ? 'diff-row-added'
                                : (st === 'removed' ? 'diff-row-removed' : (st === 'modified' ? 'diff-row-modified' : ''));
                            const fmtSide = (row) => {
                                if (!row) return '<span style="color:var(--text-secondary);">—</span>';
                                return `<code>FC${escapeHtml(row.reg_type)}@${escapeHtml(row.address)}</code> <strong>${escapeHtml(row.name)}</strong> [${escapeHtml(row.data_type)}] <code>${escapeHtml(row.tag || '-')}</code> (${escapeHtml(row.factor)} / ${escapeHtml(row.unit || '-')})`;
                            };
                            const changesHtml = item.changes && Object.keys(item.changes).length > 0
                                ? Object.entries(item.changes).map(([k, [ov, nv]]) => `<span class="diff-field-pill">${escapeHtml(k)}: <span class="val-old">${escapeHtml(ov || '∅')}</span>→<span class="val-new">${escapeHtml(nv || '∅')}</span></span>`).join(' ')
                                : '<span style="color:var(--text-secondary);">—</span>';
                            const badgeCls = st === 'added' ? 'badge-success' : (st === 'removed' ? 'badge-error' : (st === 'modified' ? 'badge-warning' : 'badge-info'));
                            tr.innerHTML = `
                                <td><span class="badge ${badgeCls}">${escapeHtml(st.toUpperCase())}</span></td>
                                <td>${fmtSide(item.left)}</td>
                                <td>${fmtSide(item.right)}</td>
                                <td>${changesHtml}</td>
                            `;
                            diffWorkbenchTableBody.appendChild(tr);
                        });
                    }
                }
                diffWorkbenchResults?.classList.remove('hidden');
            } catch (err) {
                if (!signal.aborted) showToast(`Diff error: ${err.message}`, 'error');
            } finally {
                if (!signal.aborted) {
                    diffCompareBtn.disabled = false;
                    diffCompareBtn.textContent = t('diffCompareBtn', 'Compare Definitions');
                }
            }
        });
    }

    // =========================================================================
    // Catalog Quality Observatory (/api/catalog/quality)
    // =========================================================================
    const qualityObsSourceSelect = document.getElementById('qualityObsSourceSelect');
    const loadQualityObservatoryBtn = document.getElementById('loadQualityObservatoryBtn');
    const qualityObsKpiAvgScore = document.getElementById('qualityObsKpiAvgScore');
    const qualityObsKpiTagCov = document.getElementById('qualityObsKpiTagCov');
    const qualityObsKpiTotal = document.getElementById('qualityObsKpiTotal');
    const qualityObsGradesBadges = document.getElementById('qualityObsGradesBadges');
    const qualityObsFilterInput = document.getElementById('qualityObsFilterInput');
    const qualityObsTableBody = document.getElementById('qualityObsTableBody');
    const qualityObsRequest = requestSlot();
    let qualityObsEntries = [];

    function renderQualityObservatoryTable(entries) {
        if (!qualityObsTableBody) return;
        qualityObsTableBody.innerHTML = '';
        if (!entries || entries.length === 0) {
            qualityObsTableBody.innerHTML = '<tr><td colspan="6" style="text-align:center;color:var(--text-secondary);">No quality entries found.</td></tr>';
            return;
        }
        entries.slice(0, 300).forEach(entry => {
            const tr = document.createElement('tr');
            const gradeCls = entry.score >= 88 ? 'badge-success' : (entry.score >= 60 ? 'badge-warning' : 'badge-error');
            const packText = entry.ini_packing_efficiency_pct != null ? `${entry.ini_packing_efficiency_pct}%` : '—';
            tr.innerHTML = `
                <td><code>${escapeHtml(entry.filename)}</code></td>
                <td>${escapeHtml(entry.manufacturer)} · ${escapeHtml(entry.model)}</td>
                <td>${escapeHtml(entry.register_count)}</td>
                <td><span class="badge ${gradeCls}">${escapeHtml(entry.grade)} (${escapeHtml(entry.score)})</span></td>
                <td>${escapeHtml(entry.tag_coverage_pct)}%</td>
                <td>${escapeHtml(packText)}</td>
            `;
            qualityObsTableBody.appendChild(tr);
        });
    }

    if (loadQualityObservatoryBtn && loadQualityObservatoryBtn.addEventListener) {
        loadQualityObservatoryBtn.addEventListener('click', async () => {
            const source = qualityObsSourceSelect ? qualityObsSourceSelect.value : 'production';
            const signal = qualityObsRequest.start();
            loadQualityObservatoryBtn.disabled = true;
            loadQualityObservatoryBtn.textContent = 'Analyzing...';
            try {
                const res = await fetch(`/api/catalog/quality?source=${encodeURIComponent(source)}&limit=200`, { signal });
                if (!res.ok) {
                    const errData = await res.json().catch(() => ({}));
                    throw new Error(errorDetailText(errData.detail, `HTTP ${res.status}`));
                }
                const data = await res.json();
                if (signal.aborted) return;
                qualityObsEntries = data.entries || [];
                if (qualityObsKpiTotal) qualityObsKpiTotal.textContent = String(data.total_definitions ?? 0);
                if (qualityObsKpiAvgScore) qualityObsKpiAvgScore.textContent = `${data.average_score ?? 0}/100`;
                if (qualityObsKpiTagCov) qualityObsKpiTagCov.textContent = `${data.average_tag_coverage_pct ?? 0}%`;
                if (qualityObsGradesBadges) {
                    const dist = data.grade_distribution || {};
                    qualityObsGradesBadges.innerHTML = Object.entries(dist)
                        .map(([g, cnt]) => `<span class="badge badge-info">${escapeHtml(g)}: ${escapeHtml(cnt)}</span>`)
                        .join(' ');
                }
                renderQualityObservatoryTable(qualityObsEntries);
            } catch (err) {
                if (!signal.aborted) showToast(`Quality observatory error: ${err.message}`, 'error');
            } finally {
                if (!signal.aborted) {
                    loadQualityObservatoryBtn.disabled = false;
                    loadQualityObservatoryBtn.textContent = t('qualityObsLoadBtn', 'Load Quality Observatory');
                }
            }
        });
    }

    if (qualityObsFilterInput && qualityObsFilterInput.addEventListener) {
        qualityObsFilterInput.addEventListener('input', () => {
            const q = qualityObsFilterInput.value.trim().toLowerCase();
            if (!q) {
                renderQualityObservatoryTable(qualityObsEntries);
                return;
            }
            renderQualityObservatoryTable(
                qualityObsEntries.filter(e =>
                    (e.filename && e.filename.toLowerCase().includes(q)) ||
                    (e.manufacturer && e.manufacturer.toLowerCase().includes(q)) ||
                    (e.model && e.model.toLowerCase().includes(q)) ||
                    (e.grade && e.grade.toLowerCase().includes(q))
                )
            );
        });
    }


