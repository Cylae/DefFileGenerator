document.addEventListener('DOMContentLoaded', () => {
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
                if (discoveryManualFileInput) discoveryManualFileInput.value = '';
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
});
