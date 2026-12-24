    // =========================================================================
    // Tab Navigation & Keyboard Accessibility
    // =========================================================================
    let libraryLoaded = false;
    let auditTrailLoaded = false;
    let versionsLoaded = false;
    let duplicatesLoaded = false;
    let currentLibrarySource = 'production';
    let currentCategoryFilter = '';

    const tabBindings = [
        { btnId: 'tabBtnConvert', paneId: 'tab-convert' },
        { btnId: 'tabBtnDiscovery', paneId: 'tab-discovery' },
        { btnId: 'tabBtnSunspec', paneId: 'tab-sunspec' },
        { btnId: 'tabBtnTag', paneId: 'tab-tag' },
        { btnId: 'tabBtnAudit', paneId: 'tab-audit' },
        {
            btnId: 'tabBtnLibrary',
            paneId: 'tab-library',
            onActivate: () => {
                if (!libraryLoaded) loadLibrary();
            }
        },
        {
            btnId: 'tabBtnVersions',
            paneId: 'tab-versions',
            onActivate: () => {
                if (!versionsLoaded) loadVersions();
            }
        },
        {
            btnId: 'tabBtnDuplicates',
            paneId: 'tab-duplicates',
            onActivate: () => {
                if (!duplicatesLoaded) loadDuplicates();
            }
        },
        {
            btnId: 'tabBtnAuditTrail',
            paneId: 'tab-audit-trail',
            onActivate: () => {
                if (!auditTrailLoaded) loadAuditTrail();
            }
        }
    ];

    function activateTab(index) {
        if (index < 0 || index >= tabBindings.length) return;
        const target = tabBindings[index];
        const btn = document.getElementById(target.btnId);
        if (!btn) return;
        tabBindings.forEach(other => {
            const b = document.getElementById(other.btnId);
            const p = document.getElementById(other.paneId);
            if (b) {
                if (b.classList) b.classList.remove('active');
                if (b.setAttribute) {
                    b.setAttribute('aria-selected', 'false');
                    b.setAttribute('tabindex', '-1');
                }
            }
            if (p && p.classList) {
                p.classList.remove('active');
                p.classList.add('hidden');
            }
        });
        if (btn.classList) btn.classList.add('active');
        if (btn.setAttribute) {
            btn.setAttribute('aria-selected', 'true');
            btn.setAttribute('tabindex', '0');
        }
        if (btn.focus) btn.focus();
        const pane = document.getElementById(target.paneId);
        if (pane && pane.classList) {
            pane.classList.remove('hidden');
            pane.classList.add('active');
        }
        if (target.onActivate) target.onActivate();
    }

    tabBindings.forEach(({ btnId }, idx) => {
        const btn = document.getElementById(btnId);
        if (!btn || !btn.addEventListener) return;
        btn.addEventListener('click', () => activateTab(idx));
    });

    const navTabs = document.getElementById('navTabs');
    if (navTabs && navTabs.addEventListener) {
        navTabs.addEventListener('keydown', (e) => {
            const activeIdx = tabBindings.findIndex(t => {
                const b = document.getElementById(t.btnId);
                return b && b.classList && b.classList.contains('active');
            });
            if (activeIdx === -1) return;
            if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
                if (e.preventDefault) e.preventDefault();
                activateTab((activeIdx + 1) % tabBindings.length);
            } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
                if (e.preventDefault) e.preventDefault();
                activateTab((activeIdx - 1 + tabBindings.length) % tabBindings.length);
            } else if (e.key === 'Home') {
                if (e.preventDefault) e.preventDefault();
                activateTab(0);
            } else if (e.key === 'End') {
                if (e.preventDefault) e.preventDefault();
                activateTab(tabBindings.length - 1);
            }
        });
    }

    // =========================================================================
    // Utilities: Toast, Clipboard, and HTML Escaping
    // =========================================================================
    function errorDetailText(detail, fallback) {
        if (typeof detail === 'string' && detail.trim()) return detail;
        if (!Array.isArray(detail)) return fallback;
        return detail.slice(0, 3).map(issue => {
            const field = Array.isArray(issue?.loc) ? issue.loc.slice(1).join('.') : '';
            return [field, issue?.msg].filter(Boolean).join(': ');
        }).filter(Boolean).join(' · ') || fallback;
    }

    function showToast(message, type = 'info') {
        const container = document.getElementById('toastContainer');
        if (container && container.appendChild) {
            const toast = document.createElement('div');
            toast.className = `toast toast-${type}`;
            toast.textContent = message;
            container.appendChild(toast);
            setTimeout(() => {
                if (container.removeChild) {
                    try { container.removeChild(toast); } catch { }
                }
            }, 3500);
        }
        if (type === 'error' && typeof alert === 'function' && typeof window === 'undefined') {
            alert(message);
        }
    }

    async function copyToClipboard(text, successMsg = 'Copied to clipboard!') {
        if (!text) return false;
        try {
            if (typeof navigator === 'undefined' || !navigator.clipboard || !navigator.clipboard.writeText) {
                showToast('Clipboard API is unavailable in this browser context', 'error');
                return false;
            }
            await navigator.clipboard.writeText(text);
            showToast(successMsg, 'success');
            return true;
        } catch {
            showToast('Could not copy to clipboard', 'error');
            return false;
        }
    }

    function setupTableFilter(inputEl, tbodyEl) {
        if (!inputEl || !inputEl.addEventListener || !tbodyEl) return;
        inputEl.addEventListener('input', () => {
            const q = inputEl.value.trim().toLowerCase();
            const rows = tbodyEl.children || [];
            for (let i = 0; i < rows.length; i++) {
                const row = rows[i];
                if (!row) continue;
                const text = (row.textContent || row.innerText || '').toLowerCase();
                const visible = !q || text.includes(q);
                if (row.style) row.style.display = visible ? '' : 'none';
                if (row.classList) row.classList.toggle('hidden', !visible);
            }
        });
    }

    function escapeHtml(str) {
        return String(str ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }

    function isSafeAppUrl(url) {
        if (typeof url !== 'string') return false;
        const trimmed = url.trim();
        if (!trimmed) return false;
        if (trimmed.startsWith('/') && !trimmed.startsWith('//')) return true;
        if (typeof window !== 'undefined' && window.location && window.location.origin && trimmed.startsWith(window.location.origin + '/')) return true;
        if (trimmed.startsWith('blob:') || trimmed.startsWith('data:image/')) return true;
        return false;
    }

    function formatApiErrorDetail(detail, fallback = 'Request failed') {
        if (typeof detail === 'string' && detail.trim()) return detail;
        if (Array.isArray(detail)) {
            const msgs = detail
                .map(item => (item && typeof item.msg === 'string' ? item.msg : JSON.stringify(item)))
                .filter(Boolean);
            if (msgs.length > 0) return msgs.join('; ');
        } else if (detail && typeof detail === 'object') {
            if (typeof detail.message === 'string' && detail.message.trim()) return detail.message;
            return JSON.stringify(detail);
        }
        return fallback;
    }

    function triggerDownload(content, filename, mimeType = 'text/csv;charset=utf-8;') {
        // Apollo Pillar 1 requires strict UTF-8 without BOM.
        const blob = new Blob([content], { type: mimeType });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.setAttribute('download', filename);
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    // Load Knowledge Base Stats & Dynamic Certified Counts on startup
    async function loadKnowledgeStats() {
        const pill = document.getElementById('knowledgePill');
        try {
            const [kbRes, healthRes] = await Promise.all([
                fetch('/api/knowledge-stats'),
                fetch('/api/health')
            ]);
            if (kbRes.ok) {
                const data = await kbRes.json();
                if (pill && data && data.total_mappings) {
                    pill.textContent = `🧠 ${data.total_mappings.toLocaleString()} variables`;
                }
            }
            if (healthRes.ok) {
                const healthData = await healthRes.json();
                if (healthData && healthData.stats) {
                    const { production_models, definitions_models } = healthData.stats;
                    const hasProductionCount = Number.isSafeInteger(production_models) && production_models >= 0;
                    const hasDefinitionsCount = Number.isSafeInteger(definitions_models) && definitions_models >= 0;
                    const prodCount = hasProductionCount ? production_models.toLocaleString() : '—';
                    const defsCount = hasDefinitionsCount ? definitions_models.toLocaleString() : '—';
                    const headerBadge = document.getElementById('headerModelsBadge');
                    if (headerBadge && hasProductionCount) {
                        headerBadge.textContent = `🏛️ ${prodCount} production models`;
                    }
                    const navBadge = document.getElementById('navLibraryCountBadge');
                    if (navBadge) {
                        navBadge.textContent = `(${prodCount})`;
                    }
                    const sourceProd = document.getElementById('sourceProdCount');
                    if (sourceProd) {
                        sourceProd.textContent = prodCount;
                    }
                    const sourceDefs = document.getElementById('sourceDefsCount');
                    if (sourceDefs) {
                        sourceDefs.textContent = defsCount;
                    }
                }
            }
        } catch (_) { }
    }
    loadKnowledgeStats();

    // Theme Toggle (Light / Dark Mode)
    const themeToggleBtn = document.getElementById('themeToggleBtn');
    if (themeToggleBtn) {
        try {
            if (localStorage.getItem('webdyn_theme') === 'light') document.body.classList.add('light-theme');
        } catch {
            themeToggleBtn.title = 'Theme preference is available for this session only';
        }
        themeToggleBtn.addEventListener('click', () => {
            document.body.classList.toggle('light-theme');
            const isLight = document.body.classList.contains('light-theme');
            try {
                localStorage.setItem('webdyn_theme', isLight ? 'light' : 'dark');
            } catch {
                showToast('Theme changed for this session only.', 'info');
                return;
            }
            showToast(`Theme switched to ${isLight ? 'Light' : 'Dark'} mode`, 'info');
        });
    }

    // =========================================================================
    // Helper: Wire Drag & Drop for a Zone
    // =========================================================================
    // Each operation owns its response until its input is removed or replaced.
    function requestSlot() {
        let active;
        return {
            start() {
                active?.abort();
                active = new AbortController();
                return active.signal;
            },
            cancel() { active?.abort(); }
        };
    }

    function setupDropZone(dropZoneEl, fileInputEl, onFileSelected) {
        if (!dropZoneEl || !dropZoneEl.addEventListener) return;
        dropZoneEl.setAttribute('role', 'button');
        dropZoneEl.setAttribute('tabindex', '0');
        dropZoneEl.addEventListener('keydown', event => {
            if (event.key === 'Enter' || event.key === ' ') {
                event.preventDefault();
                fileInputEl?.click();
            }
        });
        dropZoneEl.addEventListener('click', event => {
            if (event.target !== fileInputEl && !event.target.closest('label')) fileInputEl?.click();
        });
        ['dragenter', 'dragover'].forEach(eventName => {
            dropZoneEl.addEventListener(eventName, (e) => {
                if (e && e.preventDefault) e.preventDefault();
                if (dropZoneEl.classList) dropZoneEl.classList.add('dragover');
            });
        });

        ['dragleave', 'drop'].forEach(eventName => {
            dropZoneEl.addEventListener(eventName, (e) => {
                if (e && e.preventDefault) e.preventDefault();
                if (dropZoneEl.classList) dropZoneEl.classList.remove('dragover');
            });
        });

        dropZoneEl.addEventListener('drop', (e) => {
            const files = e && e.dataTransfer ? e.dataTransfer.files : [];
            if (files && files.length) onFileSelected(files[0]);
        });

        if (fileInputEl && fileInputEl.addEventListener) {
            fileInputEl.addEventListener('change', (e) => {
                const files = e && e.target ? e.target.files : [];
                if (files && files.length) onFileSelected(files[0]);
            });
        }
    }

