    // =========================================================================
    // Language Switcher (EN / FR) & WCAG 2.1 AA Live Helpers
    // =========================================================================
    const I18N = {
        en: {
            skipToMain: 'Skip to main content',
            navConvert: 'Convert datasheet',
            navDiscovery: 'Discovery',
            navSunspec: 'SunSpec Studio',
            navTag: 'SunPM tagger',
            navAudit: 'Audit & validate',
            navLibrary: 'Library',
            navVersions: 'Versions & Commits',
            navDuplicates: 'Duplicates & Quality',
            navAuditTrail: 'Audit trail',
            navLab: 'Virtual Modbus Lab',
            uploadTitle: '1. Upload a register map',
            uploadSubtitle: 'Supports PDF datasheets, Excel workbooks, delimited text, Markdown, HTML, DOCX, YAML, XML and JSON.',
            configTitle: '2. Configure the definition',
            convertBtnText: 'Extract & Generate Definition',
            batchTitle: 'Batch Multi-File Compiler',
            batchSubtitle: 'Compile up to 20 register maps at once (max 10 MiB total) with shared options and per-file scorecards.',
            batchRunBtn: 'Compile Batch',
            labTitle: 'Virtual Modbus Lab & Fault Injector',
            labSubtitle: 'Closed-loop 127.0.0.1 Modbus TCP simulation verifying CSV & Classic .ini definitions with optional deterministic fault injection.',
            labRunBtn: 'Run Loopback Verification',
            diffTitle: 'Side-by-Side Definition Diff Workbench',
            diffCompareBtn: 'Compare Definitions',
            qualityObsTitle: 'Catalog Quality Observatory',
            qualityObsLoadBtn: 'Load Quality Observatory',
        },
        fr: {
            skipToMain: 'Aller au contenu principal',
            navConvert: 'Convertir un document',
            navDiscovery: 'Découverte',
            navSunspec: 'Studio SunSpec',
            navTag: 'Tagger SunPM',
            navAudit: 'Auditer & valider',
            navLibrary: 'Bibliothèque',
            navVersions: 'Versions & Commits',
            navDuplicates: 'Doublons & Qualité',
            navAuditTrail: 'Journal d’audit',
            navLab: 'Labo Modbus Virtuel',
            uploadTitle: '1. Importer une table de registres',
            uploadSubtitle: 'Prend en charge PDF, Excel, CSV/TSV/TXT, Markdown, HTML, DOCX, YAML, XML et JSON.',
            configTitle: '2. Configurer la définition',
            convertBtnText: 'Extraire et générer la définition',
            batchTitle: 'Compilateur multi-fichiers (Lot)',
            batchSubtitle: 'Compile jusqu’à 20 tables simultanément (max 10 Mio au total) avec scorecard par fichier.',
            batchRunBtn: 'Compiler le lot',
            labTitle: 'Labo Modbus Virtuel & Injection de pannes',
            labSubtitle: 'Simulation Modbus TCP en boucle fermée sur 127.0.0.1 validant CSV et .ini Classic avec injection de pannes déterministe.',
            labRunBtn: 'Lancer la vérification en boucle',
            diffTitle: 'Comparateur côte-à-côte de définitions',
            diffCompareBtn: 'Comparer les définitions',
            qualityObsTitle: 'Observatoire qualité du catalogue',
            qualityObsLoadBtn: 'Charger l’observatoire qualité',
        }
    };

    let currentLang = 'en';
    try {
        const storedLang = localStorage.getItem('webdyn_lang');
        if (storedLang === 'fr' || storedLang === 'en') currentLang = storedLang;
    } catch { }

    function t(key, fallback) {
        return (I18N[currentLang] && I18N[currentLang][key]) || fallback || key;
    }

    function applyLanguage(lang) {
        currentLang = lang === 'fr' ? 'fr' : 'en';
        if (typeof document !== 'undefined' && document.documentElement) {
            document.documentElement.lang = currentLang;
        }
        const langBtn = document.getElementById('langToggleBtn');
        if (langBtn) {
            langBtn.textContent = currentLang === 'fr' ? '🌐 FR / EN' : '🌐 EN / FR';
            langBtn.setAttribute('data-lang', currentLang);
            langBtn.setAttribute(
                'aria-label',
                currentLang === 'fr' ? 'Basculer la langue (Français / Anglais)' : 'Switch language (English / French)'
            );
        }
        if (typeof document !== 'undefined' && typeof document.querySelectorAll === 'function') {
            document.querySelectorAll('[data-i18n]').forEach(el => {
                const key = el.getAttribute('data-i18n');
                const translated = I18N[currentLang]?.[key];
                if (translated) el.textContent = translated;
            });
        }
    }

    const langToggleBtn = document.getElementById('langToggleBtn');
    if (langToggleBtn && langToggleBtn.addEventListener) {
        langToggleBtn.addEventListener('click', () => {
            const nextLang = currentLang === 'en' ? 'fr' : 'en';
            applyLanguage(nextLang);
            try {
                localStorage.setItem('webdyn_lang', nextLang);
            } catch { }
            showToast(
                nextLang === 'fr' ? 'Interface passée en Français' : 'Interface switched to English',
                'info'
            );
        });
    }
    applyLanguage(currentLang);

    // =========================================================================
    // Tab Navigation & Keyboard Accessibility
    // =========================================================================
    let libraryLoaded = false;
    let auditTrailLoaded = false;
    let versionsLoaded = false;
    let duplicatesLoaded = false;
    let labLoaded = false;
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
        },
        {
            btnId: 'tabBtnLab',
            paneId: 'tab-lab',
            onActivate: () => {
                if (!labLoaded && typeof initLabTab === 'function') initLabTab();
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
    // Utilities: Toast, Clipboard, HTML Escaping, Packing & Scorecard Renderers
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

    function renderPackingVisualizer(containerEl, breakdown) {
        if (!containerEl) return;
        containerEl.innerHTML = '';
        if (!breakdown || !Array.isArray(breakdown.blocks) || breakdown.blocks.length === 0) {
            containerEl.innerHTML = '<div style="font-size:0.82rem;color:var(--text-secondary);">No request-packing blocks available.</div>';
            return;
        }
        const summary = document.createElement('div');
        summary.className = 'packing-summary-row';
        summary.innerHTML = `
            <span class="badge badge-info">${escapeHtml(breakdown.request_count ?? 0)} req blocks</span>
            <span class="badge badge-success">${escapeHtml(breakdown.used_words ?? 0)} used words</span>
            <span class="badge badge-warning">${escapeHtml(breakdown.gap_words ?? 0)} gap words</span>
            <span class="badge ${(breakdown.packing_efficiency_pct ?? 0) >= 75 ? 'badge-success' : 'badge-warning'}">${escapeHtml(breakdown.packing_efficiency_pct ?? 0)}% efficiency</span>
        `;
        containerEl.appendChild(summary);

        const blocksList = document.createElement('div');
        blocksList.className = 'packing-blocks-list';
        breakdown.blocks.slice(0, 60).forEach(blk => {
            const total = Math.max(1, Number(blk.reg_count || 1));
            const used = Number(blk.used_words || 0);
            const gaps = Number(blk.gap_words || 0);
            const vars = Array.isArray(blk.variables) ? blk.variables : [];
            const gapRanges = Array.isArray(blk.gaps) ? blk.gaps : [];

            const segments = [];
            const gapByOffset = new Map();
            gapRanges.forEach(g => gapByOffset.set(g.offset, g.count));
            let cursor = 0;
            while (cursor < total) {
                if (gapByOffset.has(cursor)) {
                    const cnt = Math.max(1, gapByOffset.get(cursor));
                    segments.push({ kind: 'gap', count: cnt, label: `Gap (${cnt}w @ ${blk.start_addr + cursor})` });
                    cursor += cnt;
                } else {
                    let run = 0;
                    while (cursor + run < total && !gapByOffset.has(cursor + run)) run++;
                    segments.push({ kind: 'used', count: run, label: `Used (${run}w @ ${blk.start_addr + cursor})` });
                    cursor += run;
                }
            }

            const barHtml = segments.map(seg => {
                const pct = ((seg.count / total) * 100).toFixed(2);
                const cls = seg.kind === 'gap' ? 'pack-seg-gap' : 'pack-seg-used';
                return `<span class="${cls}" style="width:${pct}%" title="${escapeHtml(seg.label)}"></span>`;
            }).join('');

            const blockEl = document.createElement('div');
            blockEl.className = 'packing-block-item';
            blockEl.innerHTML = `
                <div class="packing-block-meta">
                    <span><strong>${escapeHtml(blk.name || `Req${blk.req_index}`)}</strong> · <code>FC${escapeHtml(blk.fc)}</code> · <code>${escapeHtml(blk.start_addr)}..${escapeHtml(blk.end_addr)}</code> (${total}w)</span>
                    <span>${vars.length} vars · ${used}w used / ${gaps}w gap · <strong>${escapeHtml(blk.efficiency_pct ?? 100)}%</strong></span>
                </div>
                <div class="packing-track" role="img" aria-label="${escapeHtml(`${blk.name}: ${blk.efficiency_pct}% packing efficiency, ${used} used words, ${gaps} gap words`)}">${barHtml}</div>
            `;
            blocksList.appendChild(blockEl);
        });
        containerEl.appendChild(blocksList);
    }

    function renderScorecardBar(containerEl, scorecard) {
        if (!containerEl) return;
        if (!scorecard) {
            containerEl.classList?.add('hidden');
            containerEl.innerHTML = '';
            return;
        }
        containerEl.classList?.remove('hidden');
        const dims = scorecard.dimensions || {};
        const metrics = scorecard.metrics || {};
        const score = Number(scorecard.score ?? 0);
        const gradeClass = score >= 88 ? 'badge-success' : (score >= 60 ? 'badge-warning' : 'badge-error');
        containerEl.innerHTML = `
            <div class="scorecard-strip">
                <span class="badge ${gradeClass}">Grade ${escapeHtml(scorecard.grade || '?')} (${escapeHtml(score)}/100)</span>
                <span class="badge badge-info">Tags: ${escapeHtml(metrics.tag_coverage_pct ?? 0)}% (${escapeHtml(metrics.canonical_tag_pct ?? 0)}% canonical)</span>
                <span class="badge">Syntax ${escapeHtml(dims.syntax_and_pillars ?? 0)}/40</span>
                <span class="badge">Overlap ${escapeHtml(dims.overlap_hygiene ?? 0)}/15</span>
                <span class="badge">Semantic ${escapeHtml(dims.semantic_tags ?? 0)}/20</span>
                <span class="badge">Units ${escapeHtml(dims.units_and_scaling ?? 0)}/15</span>
                <span class="badge">Pack/Loop ${escapeHtml(dims.verification_and_packing ?? 0)}/10</span>
            </div>
        `;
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
                const versionBadge = document.getElementById('headerVersionBadge');
                if (versionBadge && healthData && healthData.version) {
                    versionBadge.textContent = `v${healthData.version} Apollo Edition`;
                }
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
