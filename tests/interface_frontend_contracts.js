// Execute the real frontend against a small DOM adapter and controlled network responses.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

class Element {
    constructor() {
        this.listeners = new Map();
        this.classes = new Set();
        this.attributes = new Map();
        this.children = [];
        this._innerHTML = 'Convert';
        this._textContent = '';
        this._inputsByName = new Map();
        this._specialChildren = new Map();
        this.value = '';
        this.disabled = false;
        this.checked = false;
        this.style = {};
        this.classList = {
            add: value => this.classes.add(value),
            remove: value => this.classes.delete(value),
            toggle: (value, enabled) => enabled ? this.classes.add(value) : this.classes.delete(value),
            contains: value => this.classes.has(value),
        };
    }
    get textContent() {
        return this._textContent || this._innerHTML.replace(/<[^>]+>/g, ' ');
    }
    set textContent(value) {
        this._textContent = value;
    }
    get innerHTML() { return this._innerHTML; }
    set innerHTML(value) {
        this._innerHTML = String(value);
        this._inputsByName.clear();
        this._specialChildren.clear();
        if (this._innerHTML === '') {
            this.children = [];
            return;
        }
        const inputRegex = /<input\b([^>]*)>/gi;
        let match;
        while ((match = inputRegex.exec(this._innerHTML)) !== null) {
            const attrs = match[1];
            const nameMatch = attrs.match(/\bname="([^"]*)"/i);
            const valMatch = attrs.match(/\bvalue="([^"]*)"/i);
            if (nameMatch) {
                const rawVal = valMatch ? valMatch[1] : '';
                const decoded = rawVal
                    .replace(/&#39;/g, "'")
                    .replace(/&quot;/g, '"')
                    .replace(/&gt;/g, '>')
                    .replace(/&lt;/g, '<')
                    .replace(/&amp;/g, '&');
                this._inputsByName.set(nameMatch[1], { value: decoded });
            }
        }
        if (this._innerHTML.includes('gen-target-btn')) {
            this._specialChildren.set('.gen-target-btn', new Element());
        }
    }
    addEventListener(name, callback) { this.listeners.set(name, callback); }
    fire(name, event = {}) { return this.listeners.get(name)?.(event); }
    appendChild(child) { this.children.push(child); }
    removeChild(child) { this.children = this.children.filter(item => item !== child); }
    setAttribute(name, value) { this.attributes.set(name, String(value)); }
    getAttribute(name) { return this.attributes.has(name) ? this.attributes.get(name) : null; }
    querySelector(selector) {
        const inputMatch = selector.match(/^input\[name="([^"]+)"\]$/);
        if (inputMatch) {
            return this._inputsByName.get(inputMatch[1]) || null;
        }
        return this._specialChildren.get(selector) || null;
    }
    querySelectorAll(selector) {
        if (selector === 'tr[data-orig-idx]') {
            return this.children.filter(child => child.getAttribute('data-orig-idx') !== null);
        }
        if (selector === 'tr[data-idx]') {
            return this.children.filter(child => child.getAttribute('data-idx') !== null);
        }
        return [];
    }
    click() {}
}

function application(initialFetch = async () => { throw new Error('No response configured'); }) {
    const elements = new Map();
    const element = id => {
        if (!elements.has(id)) elements.set(id, new Element());
        return elements.get(id);
    };
    const blobs = [];
    const alerts = [];
    const copied = [];
    const timers = [];
    const storage = new Map();
    const context = {
        AbortController, Blob, URLSearchParams,
        localStorage: {
            getItem: key => (storage.has(key) ? storage.get(key) : null),
            setItem: (key, val) => storage.set(key, String(val)),
        },
        FormData: class {
            constructor() { this._fields = new Map(); }
            append(k, v) { this._fields.set(k, v); }
            get(k) { return this._fields.has(k) ? this._fields.get(k) : null; }
        },
        navigator: {
            clipboard: {
                writeText: async text => { copied.push(text); }
            }
        },
        document: {
            getElementById: element,
            addEventListener: (_, callback) => callback(),
            createElement: () => new Element(),
            body: new Element(),
        },
        URL: { createObjectURL: blob => { blobs.push(blob); return 'blob:test'; }, revokeObjectURL() {} },
        alert: value => alerts.push(value),
        setTimeout: (callback, delay) => {
            if (!delay) callback();
            else timers.push(callback);
        },
        fetch: initialFetch,
    };
    vm.runInNewContext(fs.readFileSync(process.argv[2], 'utf8'), context);
    return { element, context, blobs, alerts, copied, timers };
}

function selectFile(app) {
    app.element('fileInput').fire('change', { target: { files: [{ name: 'map.csv', size: 10 }] } });
}

function response(data, ok = true) { return { ok, json: async () => data }; }
const validResult = {
    csv_content: 'modbusRTU;Inverter;M;X;;;;;;;\n1;3;0;U16;;N;n;0;0;;4\n',
    filename: 'output.csv', register_count: 2, extracted_count: 3, is_valid: true,
    preview: [{ Name: '<script>', Tag: 'n', Address: 0, Factor: 0 }],
};

async function main() {
    const app = application();
    const emptyCatalog = application(async url => response(url === '/api/health'
        ? { stats: { production_models: 0, definitions_models: 0 } } : {}));
    await new Promise(resolve => setImmediate(resolve));
    assert.equal(emptyCatalog.element('navLibraryCountBadge').textContent, '(0)');
    assert.equal(emptyCatalog.element('sourceProdCount').textContent, '0');
    assert.equal(emptyCatalog.element('sourceDefsCount').textContent, '0');

    // 1. Convert tab verification
    selectFile(app);
    app.context.fetch = async () => response(validResult);
    await app.element('convertBtn').fire('click');
    assert.equal(app.element('registerBadge').textContent, '2 registers generated (1 skipped)');
    assert.equal(app.element('validBadge').textContent, 'Valid');
    assert.equal(app.element('downloadBtn').disabled, false);
    assert.match(app.element('previewBody').children[0].innerHTML, /&lt;script&gt;/);
    assert.match(app.element('previewBody').children[0].innerHTML, /<code>0<\/code>/);
    app.element('downloadBtn').fire('click');
    // Apollo Pillar 1 requires strict UTF-8 without BOM (must NOT start with EF BB BF).
    const downloadedBytes = Array.from(new Uint8Array(await app.blobs[0].arrayBuffer()));
    assert.notDeepEqual(downloadedBytes.slice(0, 3), [239, 187, 191]);
    assert.equal(Buffer.from(downloadedBytes).toString('utf8').startsWith('modbusRTU;'), true);

    // Clipboard and filter checks on Convert tab
    await app.element('copyBtn').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.copied.length >= 1, true);
    assert.match(app.copied[0], /modbusRTU/);
    assert.equal(app.element('toastContainer').children.length >= 1, true);

    app.element('previewFilterInput').value = 'script';
    app.element('previewFilterInput').fire('input');
    assert.equal(app.element('previewBody').children[0].classList.contains('hidden'), false);

    app.context.fetch = async () => response({ ...validResult, is_valid: false });
    await app.element('convertBtn').fire('click');
    assert.equal(app.element('validBadge').textContent, 'Invalid');
    assert.equal(app.element('validBadge').classList.contains('badge-success'), false);
    assert.equal(app.element('downloadBtn').disabled, true);

    app.context.fetch = async () => response({ detail: 'Bad document' }, false);
    await app.element('convertBtn').fire('click');
    assert.equal(app.element('resultsSection').classList.contains('hidden'), true);
    assert.equal(app.element('downloadBtn').disabled, true);
    assert.equal(app.alerts.length, 1);

    let finishRequest;
    app.context.fetch = () => new Promise(resolve => { finishRequest = resolve; });
    const pending = app.element('convertBtn').fire('click');
    app.element('removeFileBtn').fire('click');
    finishRequest(response(validResult));
    await pending;
    assert.equal(app.element('resultsSection').classList.contains('hidden'), true);
    assert.equal(app.element('convertBtn').disabled, true);
    assert.equal(app.element('downloadBtn').disabled, true);

    selectFile(app);
    app.context.fetch = async () => response(validResult);
    await app.element('convertBtn').fire('click');
    app.element('convertForm').fire('input');
    assert.equal(app.element('resultsSection').classList.contains('hidden'), true);
    assert.equal(app.element('downloadBtn').disabled, true);

    // Edits can interrupt decoding a response after the initial fetch has resolved.
    let finishBody;
    app.context.fetch = async () => ({ ok: true, json: () => new Promise(resolve => { finishBody = resolve; }) });
    const reading = app.element('convertBtn').fire('click');
    await new Promise(resolve => setImmediate(resolve));
    app.element('convertForm').fire('input');
    finishBody(validResult);
    await reading;
    assert.equal(app.element('resultsSection').classList.contains('hidden'), true);
    assert.equal(app.element('downloadBtn').disabled, true);
    assert.equal(app.element('convertBtn').disabled, false);
    assert.equal(app.element('convertBtn').innerHTML, 'Convert');

    // 2. Tab Navigation Contracts
    app.element('tabBtnTag').fire('click');
    assert.equal(app.element('tabBtnTag').classList.contains('active'), true);
    assert.equal(app.element('tabBtnConvert').classList.contains('active'), false);
    assert.equal(app.element('tab-tag').classList.contains('active'), true);
    assert.equal(app.element('tab-convert').classList.contains('hidden'), true);

    // Keyboard navigation: ArrowRight moves from tab-tag to tab-audit
    app.element('navTabs').fire('keydown', { key: 'ArrowRight', preventDefault: () => {} });
    assert.equal(app.element('tabBtnAudit').classList.contains('active'), true);
    assert.equal(app.element('tab-audit').classList.contains('active'), true);

    // Switch back to tag tab for tagger tests
    app.element('tabBtnTag').fire('click');

    // 3. SunPM Tagger Tab Flow
    app.element('tagFileInput').fire('change', { target: { files: [{ name: 'inverter.csv', size: 1024 }] } });
    assert.equal(app.element('tagProcessBtn').disabled, false);
    app.context.fetch = async () => response({
        success: true,
        filename: 'tagged_inverter.csv',
        tags_updated: 15,
        register_count: 50,
        preview: [{ Name: 'Active Power', Tag: 'P_AC', Address: 30001, Type: 'U16', Unit: 'W', Action: '4' }],
        csv_content: 'sample_csv'
    });
    await app.element('tagProcessBtn').fire('click');
    assert.equal(app.element('tagCountBadge').textContent, '15 tags updated');
    assert.equal(app.element('tagRegisterBadge').textContent, '50 registers');
    assert.equal(app.element('tagResultsSection').classList.contains('hidden'), false);
    await app.element('tagCopyBtn').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.copied.includes('sample_csv'), true);

    // 4. Auditor Tab Flow (Errors & Fix applied)
    app.element('tabBtnAudit').fire('click');
    assert.equal(app.element('tab-audit').classList.contains('active'), true);
    app.element('auditFileInput').fire('change', { target: { files: [{ name: 'defective.csv', size: 512 }] } });
    assert.equal(app.element('auditProcessBtn').disabled, false);
    app.context.fetch = async () => response({
        success: true,
        filename: 'defective.csv',
        valid: false,
        register_count: 30,
        error_count: 2,
        warning_count: 1,
        issues: [
            { level: 'error', field: 'Info2', message: 'Address overlap at 40001' },
            { level: 'error', field: 'Tag', message: 'Duplicate tag P_AC' },
            { level: 'warning', field: 'Unit', message: 'Non-canonical unit kwh' }
        ],
        fixed_csv_content: 'repaired_csv_content'
    });
    await app.element('auditProcessBtn').fire('click');
    assert.equal(app.element('auditStatusBadge').textContent, 'Issues Found');
    assert.equal(app.element('auditRegistersBadge').textContent, '30 registers');
    assert.equal(app.element('auditErrorsBadge').textContent, '2 errors');
    assert.equal(app.element('auditWarningsBadge').textContent, '1 warnings');
    assert.equal(app.element('auditDownloadFixedBtn').classList.contains('hidden'), false);
    assert.equal(app.element('auditCopyFixedBtn').classList.contains('hidden'), false);
    assert.equal(app.element('auditIssuesList').children.length, 3);
    await app.element('auditCopyFixedBtn').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.copied.includes('repaired_csv_content'), true);

    for (const [action, remove, result] of [
        ['tagProcessBtn', 'tagRemoveFileBtn', 'tagResultsSection'],
        ['auditPillarsBtn', 'auditRemoveFileBtn', 'pillarsResultsSection'],
        ['auditProcessBtn', 'auditRemoveFileBtn', 'auditResultsSection'],
    ]) {
        if (action.startsWith('audit')) {
            app.element('auditFileInput').fire('change', { target: { files: [{name:'pending.csv', size:20}] } });
        }
        let finish;
        app.context.fetch = () => new Promise(resolve => { finish = resolve; });
        const pending = app.element(action).fire('click');
        app.element(remove).fire('click');
        finish(response({success: true, is_valid: true, csv_content: 'obsolete'}));
        await pending;
        assert.equal(app.element(result).classList.contains('hidden'), true);
        assert.equal(app.element(action).disabled, true);
    }

    // 5. Equipment Library Flow (Tab 4)
    const sampleLibrary = [
        { filename: 'INV_Huawei_SUN2000.csv', category: 'Inverter', manufacturer: 'Huawei', model: 'SUN2000', size_kb: 12.5, pillars_valid: false },
        { filename: 'MET_ABB_B23.csv', category: 'Meter', manufacturer: 'ABB', model: 'B23', size_kb: 8.2,
            source: 'definitions', relative_path: 'ABB/B23/WebdynSunPM/MET_ABB_B23.csv' },
        { filename: 'COM_Sungrow_TI_20251013_Generic.csv', category: 'Logger', manufacturer: 'Sungrow', model: 'TI_20251013',
            size_kb: 40.0, pillars_valid: true, deployment_warning: 'DO NOT DEPLOY - IEC 104 telemetry address 33303 in Modbus map' }
    ];
    app.context.fetch = async () => response(sampleLibrary);
    app.element('tabBtnLibrary').fire('click');
    // Allow promise tick
    await new Promise(r => setImmediate(r));
    assert.equal(app.element('libraryCountBadge').textContent, '3 models');
    assert.equal(app.element('libraryTableBody').children.length, 3);
    assert.match(app.element('libraryTableBody').children[0].innerHTML, /5 Pillars Issues/);
    assert.doesNotMatch(app.element('libraryTableBody').children[1].innerHTML, /5 Pillars PASS/);
    assert.match(app.element('libraryTableBody').children[2].innerHTML, /DO NOT DEPLOY/);
    assert.doesNotMatch(app.element('libraryTableBody').children[2].innerHTML, /5 Pillars PASS/);

    // Search filter
    app.element('librarySearchInput').value = 'ABB';
    app.element('librarySearchInput').fire('input');
    assert.equal(app.element('libraryTableBody').children.length, 1);
    const pinnedUrl = '/api/library/MET_ABB_B23.csv?source=definitions&relative_path=ABB%2FB23%2FWebdynSunPM%2FMET_ABB_B23.csv';
    assert.ok(app.element('libraryTableBody').children[0].innerHTML.includes(pinnedUrl.replace('&', '&amp;')));

    assert.equal(app.element('libraryCountBadge').textContent, '1 model');
    let completeSlow;
    app.context.fetch = () => new Promise(resolve => { completeSlow = resolve; });
    app.element('sourceProductionBtn').fire('click');
    app.context.fetch = async () => response(sampleLibrary);
    app.element('sourceSupplementaryBtn').fire('click');
    await new Promise(r => setImmediate(r));
    completeSlow(response([]));
    await new Promise(r => setImmediate(r));
    assert.equal(app.element('libraryTableBody').children.length, 1);
    assert.equal(app.element('libraryCountBadge').textContent, '1 model');

    let inspectedUrl;
    app.context.fetch = async url => {
        inspectedUrl = url;
        return response({ manufacturer: 'ABB', model: 'B23', category: 'Meter', registers: [] });
    };
    const attributes = {
        'data-file': sampleLibrary[1].filename,
        'data-source': sampleLibrary[1].source,
        'data-relative-path': sampleLibrary[1].relative_path,
    };
    app.element('libraryTableBody').fire('click', {
        target: { closest: () => ({ getAttribute: name => attributes[name] }) },
    });
    await new Promise(r => setImmediate(r));
    assert.equal(inspectedUrl, pinnedUrl.replace('.csv?', '.csv/inspect?'));
    assert.equal(app.element('inspectDownloadLink').href, pinnedUrl);

    let finishOldInspection;
    app.context.fetch = () => new Promise(resolve => { finishOldInspection = resolve; });
    const selectInspection = overrides => app.element('libraryTableBody').fire('click', {
        target: { closest: () => ({ getAttribute: name => ({ ...attributes, ...overrides })[name] }) },
    });
    selectInspection({});
    app.element('closeInspectModalBtn').fire('click');
    app.context.fetch = async () => response({ manufacturer: 'ABB', model: 'B23 Current', category: 'Meter', registers: [] });
    selectInspection({ 'data-relative-path': 'ABB/Other/WebdynSunPM/MET_ABB_B23.csv' });
    await new Promise(r => setImmediate(r));
    finishOldInspection(response({ manufacturer: 'ABB', model: 'Stale', category: 'Meter', registers: [] }));
    await new Promise(r => setImmediate(r));
    assert.match(app.element('inspectModalMeta').textContent, /B23 Current/);

    // The preview cap must leave the complete definition and operation fields intact.
    const longDefinition = Array.from({ length: 1001 }, (_, index) => ({
        index: index + 1, reg_type: '3', address: index, data_type: 'U16', name: `Register ${index}`,
        operation: index === 0 ? 'scale-reference' : '', factor: '1.000000', offset: '0.000000', action: '4',
    }));
    app.context.fetch = async () => response({
        filename: attributes['data-file'], manufacturer: 'ABB', category: 'Meter', model: 'B23', registers: longDefinition,
    });
    selectInspection({});
    await new Promise(r => setImmediate(r));
    app.element('inspectEditModeBtn').fire('click');
    app.element('inspectTableBody').children[0].fire('input', { target: { name: 'name', value: 'Edited' } });
    let submittedDefinition;
    app.context.fetch = async (_, options) => {
        submittedDefinition = JSON.parse(options.body);
        return response({ csv_content: 'test', register_count: longDefinition.length, is_valid: true });
    };
    await app.element('inspectSaveBtn').fire('click');
    assert.equal(submittedDefinition.registers.length, 1001);
    assert.equal(submittedDefinition.registers[0].operation, 'scale-reference');
    assert.equal(submittedDefinition.registers[0].name, 'Edited');
    assert.equal(submittedDefinition.registers[0].address, 0);

    // 6. Autonomous Discovery Flow (Phase B)
    app.element('tabBtnDiscovery').fire('click');
    assert.equal(app.element('tabBtnDiscovery').classList.contains('active'), true);
    assert.equal(app.element('tab-discovery').classList.contains('active'), true);

    // Test real flat DiscoveryResponse schema returned by web/app.py
    const discoveryApiResponse = {
        success: true,
        status: 'VALIDATED_OFFLINE',
        query: 'Huawei SUN2000-100KTL',
        manufacturer: 'Huawei',
        model: 'SUN2000-100KTL',
        document_title: 'SUN2000 Modbus Protocol',
        document_url: 'https://solar.huawei.com/doc.pdf',
        document_sha256: 'abcdef1234567890abcdef1234567890',
        register_count: 45,
        identity: { manufacturer: 'Huawei', model_family: 'SUN2000', exact_model: 'SUN2000-100KTL', confidence_score: 1.0 },
        document: { title: 'SUN2000 Modbus Protocol', source_url: 'https://solar.huawei.com/doc.pdf' },
        fetch: { sha256: 'abcdef1234567890abcdef1234567890', outcome: 'SUCCESS' },
        preview: [
            { Address: 30000, Name: 'Model Name', Tag: '', Type: 'STR', Factor: 1.0, Offset: 0.0, Unit: '', Action: 4 },
            { Address: 32064, Name: 'Input Power', Tag: 'P_DC', Type: 'U32', Factor: 0.001, Offset: 0.0, Unit: 'kW', Action: 0 }
        ],
        validation: { status: 'VALIDATED_OFFLINE', pillar_statuses: { pillar_1: true } },
        csv_content: 'Modbus;Inverter;Huawei;SUN2000-100KTL;;;;;;;\r\n1;3;30000;STR;;Model Name;;1.000000;0.000000;;4\r\n2;3;32064;U32;;Input Power;P_DC;0.001000;0.000000;kW;0\r\n',
        evidence_report: '# Evidence Report\nModel: Huawei SUN2000-100KTL\n'
    };

    app.element('discoveryQueryInput').value = 'Huawei SUN2000-100KTL';
    app.context.fetch = async () => response(discoveryApiResponse);
    await app.element('discoveryRunBtn').fire('click');

    assert.equal(app.element('discoveryRegistersBadge').textContent, '45 registers');
    assert.equal(app.element('discoveryPillarsBadge').textContent, '5 Pillars Compliant');
    assert.equal(app.element('discoveryResultsSection').classList.contains('hidden'), false);
    assert.equal(app.element('discoveryPreviewBody').children.length, 2);
    assert.match(app.element('discoveryPreviewBody').children[1].innerHTML, /<code>P_DC<\/code>/);
    assert.match(app.element('discoveryPreviewBody').children[1].innerHTML, /<td>0<\/td>/);

    // Discovery manual upload forwards the typed query into FormData
    let uploadedFormData = null;
    app.context.fetch = async (url, options) => {
        if (url === '/api/discovery/upload') uploadedFormData = options.body;
        return response(discoveryApiResponse);
    };
    await app.element('discoveryManualFileInput').fire('change', { target: { files: [{ name: 'manual.csv', size: 128 }] } });
    assert.equal(uploadedFormData.get('query'), 'Huawei SUN2000-100KTL');

    // Discovery Copy & Download
    await app.element('discoveryCopyBtn').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.copied.some(c => c.includes('32064;U32')), true);

    const prevBlobs = app.blobs.length;
    app.element('discoveryDownloadBtn').fire('click');
    assert.equal(app.blobs.length, prevBlobs + 1);

    app.element('discoveryEvidenceBtn').fire('click');
    assert.equal(app.blobs.length, prevBlobs + 2);

    // Inspect Modal download uses edited CSV after Save & Re-validate
    const editedBlobsBefore = app.blobs.length;
    let preventedDefault = false;
    app.element('inspectDownloadLink').fire('click', { preventDefault: () => { preventedDefault = true; } });
    assert.equal(preventedDefault, true);
    assert.equal(app.blobs.length, editedBlobsBefore + 1);
    assert.equal(Buffer.from(new Uint8Array(await app.blobs[app.blobs.length - 1].arrayBuffer())).toString('utf8'), 'test');

    // 7. Inspect Modal: metaText global leak, address 0 preservation, filtered/1000+ save preservation
    const inspectPayload = {
        success: true,
        filename: 'INV_Test_Zero.csv',
        category: 'Inverter',
        manufacturer: 'TestMfg',
        model: 'ZeroModel',
        size_kb: 1.5,
        register_count: 3,
        pillars_valid: true,
        header: { protocol: 'Modbus', forced_write: '3' },
        registers: [
            { index: 1, reg_type: '3', address: 0, data_type: 'U16', operation: '', name: 'ZeroAddressReg', tag: 'V_AC', factor: 0, offset: 0, unit: 'V', action: 4 },
            { index: 2, reg_type: '3', address: 40001, data_type: 'U16', operation: '', name: 'TargetReg', tag: 'P_AC', factor: '1.000000', offset: '0.000000', unit: 'W', action: '4' },
            { index: 3, reg_type: '3', address: 40002, data_type: 'U16', operation: '', name: 'TailReg', tag: 'F_AC', factor: '0.010000', offset: '0.000000', unit: 'Hz', action: '4' }
        ],
        csv_content: 'Modbus;Inverter;TestMfg;ZeroModel;;;;;;;\n'
    };
    app.context.fetch = async () => response(inspectPayload);
    app.element('libraryTableBody').fire('click', {
        target: {
            closest: sel => sel === '.inspect-lib-btn'
                ? { getAttribute: attr => attr === 'data-file' ? 'INV_Test_Zero.csv' : null }
                : null
        }
    });
    await new Promise(r => setImmediate(r));
    assert.equal('metaText' in app.context, false);
    assert.equal(app.element('inspectModalMeta').textContent, 'TestMfg • ZeroModel • Inverter • 1.5 KB');

    // Enter Edit Mode and verify address 0 is rendered as "0", not empty string
    app.element('inspectEditModeBtn').fire('click');
    const firstAddrInput = app.element('inspectTableBody').children[0].querySelector('input[name="address"]');
    assert.equal(firstAddrInput.value, '0');
    const firstFactorInput = app.element('inspectTableBody').children[0].querySelector('input[name="factor"]');
    assert.equal(firstFactorInput.value, '0');

    // Filter down to only TargetReg, edit it, and save — verify all 3 registers are preserved
    app.element('inspectFilterInput').value = 'TargetReg';
    app.element('inspectFilterInput').fire('input');
    assert.equal(app.element('inspectTableBody').children.length, 1);
    const filteredRow = app.element('inspectTableBody').children[0];
    filteredRow.querySelector('input[name="name"]').value = 'TargetRegEdited';
    filteredRow.fire('input', { target: { name: 'name', value: 'TargetRegEdited' } });

    let savedRevalidateBody = null;
    app.context.fetch = async (_url, opts) => {
        savedRevalidateBody = JSON.parse(opts.body);
        return response({
            success: true,
            is_valid: true,
            filename: 'INV_Test_Zero.csv',
            register_count: savedRevalidateBody.registers.length,
            issues: [],
            csv_content: 'updated_csv'
        });
    };
    await app.element('inspectSaveBtn').fire('click');
    assert.equal(savedRevalidateBody.forced_write, '3');
    assert.equal(savedRevalidateBody.registers.length, 3);
    assert.equal(savedRevalidateBody.registers[0].address, 0);
    assert.equal(savedRevalidateBody.registers[0].name, 'ZeroAddressReg');
    assert.equal(savedRevalidateBody.registers[1].name, 'TargetRegEdited');
    assert.equal(savedRevalidateBody.registers[2].name, 'TailReg');
    assert.deepEqual(savedRevalidateBody.registers.map(r => r.index), [1, 2, 3]);

    let finishSave;
    app.context.fetch = () => new Promise(resolve => { finishSave = resolve; });
    const slowSave = app.element('inspectSaveBtn').fire('click');
    filteredRow.fire('input', {target: {name: 'name', value: 'Newer edit'}});
    finishSave(response({is_valid: true, csv_content: 'obsolete'}));
    await slowSave;
    assert.equal(app.element('inspectDownloadLink').classList.contains('hidden'), true);
    assert.equal(app.element('inspectCopyBtn').disabled, true);

    // Also verify > 1000 registers are not truncated on Save
    const largeRegs = Array.from({ length: 1005 }, (_, i) => ({
        index: i + 1,
        reg_type: '3',
        address: i,
        data_type: 'U16',
        operation: '',
        name: `Reg_${i}`,
        tag: '',
        factor: '1.000000',
        offset: '0.000000',
        unit: '',
        action: '4'
    }));
    app.context.fetch = async () => response({ ...inspectPayload, register_count: 1005, registers: largeRegs });
    app.element('libraryTableBody').fire('click', {
        target: {
            closest: sel => sel === '.inspect-lib-btn'
                ? { getAttribute: attr => attr === 'data-file' ? 'INV_Large.csv' : null }
                : null
        }
    });
    await new Promise(r => setImmediate(r));
    app.element('inspectEditModeBtn').fire('click');
    let largeSavedBody = null;
    app.context.fetch = async (_url, opts) => {
        largeSavedBody = JSON.parse(opts.body);
        return response({
            success: true,
            is_valid: true,
            filename: 'INV_Large.csv',
            register_count: largeSavedBody.registers.length,
            issues: [],
            csv_content: 'updated_large_csv'
        });
    };
    await app.element('inspectSaveBtn').fire('click');
    assert.equal(largeSavedBody.registers.length, 1005);
    assert.equal(largeSavedBody.registers[1004].name, 'Reg_1004');
    assert.equal(largeSavedBody.registers[0].address, 0);

    // 8. SunSpec Studio: sunspecStudioPortsInput + HTML escaping
    app.element('sunspecQueryInput').value = 'SMA Sunny Tripower 160';
    app.element('sunspecStudioPortsInput').value = '6';
    app.context.fetch = async () => response({
        success: true,
        should_generate: true,
        is_forced: false,
        reason: 'Detected SunSpec models',
        detected_models: [1, 103, 160],
        targets: [
            {
                prefix: 'INV',
                manufacturer: 'SMA',
                model_name: 'STP',
                profile: 'Legacy',
                topology: 'ThreePhase',
                model_ids: [1, 103, 160],
                base_address: 40000,
                common_model_length: 65,
                filename: 'INV_SMA_STP.csv'
            },
            {
                prefix: 'INV',
                manufacturer: 'SMA',
                model_name: 'STP_NoMPPT',
                profile: 'Legacy',
                topology: 'ThreePhase',
                model_ids: [1, 103],
                base_address: 40000,
                common_model_length: 65,
                filename: 'INV_SMA_STP_NoMPPT.csv'
            }
        ]
    });
    await app.element('sunspecEvaluateBtn').fire('click');
    assert.equal(app.element('sunspecTargetsList').children.length, 2);
    assert.equal(app.element('sunspecTargetsList').children[0].innerHTML.includes('1, 103, 160'), true);

    const sunspecGenPayloads = [];
    app.context.fetch = async (_url, opts) => {
        sunspecGenPayloads.push(JSON.parse(opts.body));
        return response({ success: true, filename: 'INV_SMA_STP.csv', register_count: 10, csv_content: 'csv' });
    };
    await app.element('sunspecTargetsList').children[0].querySelector('.gen-target-btn').fire('click');
    await app.element('sunspecTargetsList').children[1].querySelector('.gen-target-btn').fire('click');
    assert.equal(sunspecGenPayloads[0].mppt_ports, 6);
    assert.equal(sunspecGenPayloads[1].mppt_ports, 0);

    // Fallback to 4 when sunspecStudioPortsInput is 0 and model 714 is present
    app.element('sunspecStudioPortsInput').value = '0';
    app.context.fetch = async () => response({
        success: true,
        should_generate: true,
        is_forced: false,
        reason: 'Detected DER700',
        detected_models: [1, 701, 714],
        targets: [
            {
                prefix: 'INV',
                manufacturer: 'SMA',
                model_name: 'DER',
                profile: 'DER700',
                topology: 'ThreePhase',
                model_ids: [1, 701, 714],
                base_address: 40000,
                common_model_length: 65,
                filename: 'INV_SMA_DER.csv'
            }
        ]
    });
    await app.element('sunspecEvaluateBtn').fire('click');
    app.context.fetch = async (_url, opts) => {
        sunspecGenPayloads.push(JSON.parse(opts.body));
        return response({ success: true, filename: 'INV_SMA_DER.csv', register_count: 10, csv_content: 'csv' });
    };
    await app.element('sunspecTargetsList').children[0].querySelector('.gen-target-btn').fire('click');
    assert.equal(sunspecGenPayloads[2].mppt_ports, 4);

    const beforeStaleTarget = app.blobs.length;
    const targetButton = app.element('sunspecTargetsList').children[0].querySelector('.gen-target-btn');
    let completeGeneration;
    app.context.fetch = () => new Promise(resolve => { completeGeneration = resolve; });
    const pendingGeneration = targetButton.fire('click');
    app.element('sunspecQueryInput').fire('input');
    completeGeneration(response({ success: true, filename: 'old.csv', csv_content: 'old' }));
    await pendingGeneration;
    assert.equal(app.blobs.length, beforeStaleTarget);
    assert.equal(app.element('sunspecResultsSection').classList.contains('hidden'), true);

    // 9. Inspector Companion .ini, Wiring Viewer, Paired ZIP Link & Stale-Response Guard
    app.context.fetch = async url => {
        if (url.includes('/inspect')) {
            return response({
                filename: 'MET_Shelly_Pro_3EM_Generic.csv',
                manufacturer: 'Shelly',
                model: 'Pro_3EM',
                category: 'Meter',
                size_kb: 2.1,
                register_count: 23,
                pillars_valid: true,
                registers: [],
                csv_content: 'Modbus;Meter;Shelly;Pro_3EM;;;;;;;\r\n',
            });
        }
        if (url.includes('/companion-ini')) {
            return response({
                success: true,
                filename: 'MET_Shelly_Pro_3EM_Generic.csv',
                exists: true,
                ini_filename: 'MET_Shelly_Pro_3EM_Generic.ini',
                verified: true,
                request_count: 2,
                variable_count: 23,
                requests: [
                    { reqIndex: '1', reqName: 'Req_1', reqReadFctCode: '4', reqWriteFctCode: '0', reqStartRegister: '31000', reqNbRegisters: '30', reqEnableReading: '1', reqEnableWriting: '0' },
                ],
                omitted_64bit_registers: [
                    { index: '99', fc: '4', address: '31200', data_type: 'U64', name: 'Total_Energy_64' },
                ],
                raw_preview: 'Modbus_RequestsTables={\n1;Req_1;4;0;31000;30;1;0;;\n}\n',
            });
        }
        if (url.includes('/wiring')) {
            return response({
                success: true,
                filename: 'MET_Shelly_Pro_3EM_Generic.csv',
                manufacturer: 'Shelly',
                model: 'Pro_3EM',
                has_range_diagram: true,
                range_image_url: '/api/wiring/image/range/Shelly__Pro_3EM.png',
                hd_plates: [
                    { filename: 'wiring_evse_smartmeters_io_ct_safety.png', title: 'Sheet 19', category: 'EVSE / Meter', image_url: '/api/wiring/image/plate/wiring_evse_smartmeters_io_ct_safety.png' },
                ],
            });
        }
        return response({});
    };
    const shellyAttrs = {
        'data-file': 'MET_Shelly_Pro_3EM_Generic.csv',
        'data-source': 'production',
        'data-relative-path': 'Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv',
    };
    app.element('libraryTableBody').fire('click', {
        target: { closest: sel => sel === '.inspect-lib-btn' ? { getAttribute: name => shellyAttrs[name] } : null },
    });
    await new Promise(r => setImmediate(r));
    assert.equal(
        app.element('inspectBundleLink').href,
        '/api/library/MET_Shelly_Pro_3EM_Generic.csv/bundle?source=production&relative_path=Shelly%2FPro_3EM%2FWebdynSunPM%2FMET_Shelly_Pro_3EM_Generic.csv'
    );
    assert.equal(app.element('inspectTabRegisters').getAttribute('aria-selected'), 'true');
    assert.equal(app.element('inspectPanelIni').hidden, true);

    app.element('inspectTabIni').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.element('inspectTabIni').getAttribute('aria-selected'), 'true');
    assert.equal(app.element('inspectPanelIni').hidden, false);
    assert.equal(app.element('inspectIniReqBadge').textContent, '2 requests');
    assert.equal(app.element('inspectIniVarBadge').textContent, '23 variables');
    assert.equal(app.element('inspectIniOmittedBox').classList.contains('hidden'), false);
    assert.equal(app.element('inspectIniRequestsBody').children.length, 1);

    app.element('inspectTabWiring').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.element('inspectTabWiring').getAttribute('aria-selected'), 'true');
    assert.equal(app.element('inspectPanelWiring').hidden, false);
    assert.equal(app.element('inspectWiringRangeImg').src, '/api/wiring/image/range/Shelly__Pro_3EM.png');
    assert.equal(app.element('inspectWiringPlatesGrid').children.length, 1);

    // Keyboard tab navigation (ArrowLeft from Wiring -> Classic .ini)
    app.element('inspectSubTabs').fire('keydown', { key: 'ArrowLeft', preventDefault: () => {} });
    assert.equal(app.element('inspectTabIni').getAttribute('aria-selected'), 'true');
    assert.equal(app.element('inspectPanelIni').hidden, false);

    // Lightbox modal opens with selected range diagram URL
    let zoomOpened = false;
    app.element('wiringZoomDialog').showModal = () => { zoomOpened = true; };
    app.element('inspectWiringRangeImg').fire('click');
    assert.equal(zoomOpened, true);
    assert.equal(app.element('wiringZoomImg').src, '/api/wiring/image/range/Shelly__Pro_3EM.png');

    // Exact hash clusters must prevent Compliant status and render in duplicates table
    app.context.fetch = async url => {
        if (url.includes('/api/duplicates')) {
            return response({
                total_files_scanned: 10,
                total_duplicate_files: 1,
                exact_hash_clusters: [
                    {
                        canonical_file: 'MET_Acme_M100.csv',
                        duplicate_files: ['MET_Acme_M100_copy.csv'],
                        models: ['M100'],
                        register_count: 12,
                    },
                ],
                category_conflict_clusters: [],
                alias_clusters: [],
                exact_body_clusters: [],
            });
        }
        return response({});
    };
    app.element('scanDuplicatesBtn').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.element('dupGlobalStatusBadge').className, 'badge badge-warning');
    assert.match(app.element('dupGlobalStatusBadge').textContent, /Duplicates Detected/);
    assert.equal(app.element('categoryConflictBody').children.length, 1);
    assert.match(app.element('categoryConflictBody').children[0].innerHTML, /MET_Acme_M100_copy\.csv/);

    // Discovery Other / IO categories map to OTH_ filename prefix
    app.context.fetch = async () => response({
        success: true,
        status: 'VALIDATED_OFFLINE',
        identity: { manufacturer: 'Advantech', exact_model: 'ADAM6050', category: 'IO' },
        csv_content: 'Modbus;IO;Advantech;ADAM6050;;;;;;;\r\n',
        preview: [{ Address: 0, Name: 'DI0', Tag: '', Type: 'U16', Factor: 1, Offset: 0, Unit: '', Action: 4 }],
    });
    app.element('discoveryQueryInput').value = 'Advantech ADAM6050';
    await app.element('discoveryRunBtn').fire('click');
    const origCreateElement = app.context.document.createElement;
    const createdElements = [];
    app.context.document.createElement = tag => {
        const el = origCreateElement(tag);
        createdElements.push(el);
        return el;
    };
    app.element('discoveryDownloadBtn').fire('click');
    assert.equal(createdElements.at(-1).getAttribute('download'), 'OTH_Advantech_ADAM6050.csv');
    app.context.document.createElement = origCreateElement;

    // 10. Milestone E: Converter FormData booleans, Profile Switcher extras & Reset cleanup
    let capturedConvertFormData = null;
    app.element('sortRegistersCheck').checked = false;
    app.element('canonicalizeUnitsCheck').checked = true;
    app.element('extractUnitsCheck').checked = false;
    app.element('emitIniCheck').checked = true;
    app.element('verifyLoopbackCheck').checked = false;
    app.element('previewFilterInput').value = 'stale_filter';
    app.element('fileInput').files = [{ name: 'inv.csv', size: 100 }];
    await app.element('fileInput').fire('change');
    app.context.fetch = async (_url, opts) => {
        capturedConvertFormData = opts.body;
        return response({
            filename: 'INV_Acme_M1.csv',
            csv_content: 'Modbus;Inverter;Acme;M1;;;;;;;\r\n',
            preview: [{ Address: 0, Name: 'Pac', Tag: 'P_AC', Type: 'U16', Factor: 1, Offset: 0, Unit: 'W', Action: 4 }],
            register_count: 1,
            extracted_count: 1,
            is_valid: true,
            ini_content: '[Modbus]\n',
            ini_filename: 'INV_Acme_M1.ini',
            scorecard: { grade: 'A', score: 96 },
            loopback: { passed: true, csv_signals_verified: 1 },
            sunspec_files: [
                {
                    filename: 'INV_Acme_M1_SunSpec.csv',
                    csv_content: 'Modbus;Inverter;Acme;M1_SS;;;;;;;\r\n',
                    preview: [],
                    register_count: 2,
                    profile: '701',
                    topology: '3P',
                    is_valid: true,
                },
            ],
        });
    };
    await app.element('convertBtn').fire('click');
    assert.equal(capturedConvertFormData.get('sort_registers'), 'false');
    assert.equal(capturedConvertFormData.get('canonicalize_units'), 'true');
    assert.equal(capturedConvertFormData.get('extract_units_from_name'), 'false');
    assert.equal(capturedConvertFormData.get('emit_classic_ini'), 'true');
    assert.equal(capturedConvertFormData.get('verify_loopback'), 'false');
    assert.equal(app.element('previewFilterInput').value, '');
    assert.equal(app.element('convertFileSwitcher').classList.contains('hidden'), false);
    assert.equal(app.element('downloadIniBtn').classList.contains('hidden'), false);
    assert.equal(app.element('qualityScoreBadge').classList.contains('hidden'), false);
    assert.equal(app.element('loopbackBadge').classList.contains('hidden'), false);

    // Switch to SunSpec pill -> native-only extras hide; switch back to Native -> restored
    const pills = app.element('convertProfilePills').children;
    assert.equal(pills.length, 2);
    pills[1].fire('click');
    assert.equal(app.element('downloadIniBtn').classList.contains('hidden'), true);
    assert.equal(app.element('qualityScoreBadge').classList.contains('hidden'), true);
    assert.equal(app.element('loopbackBadge').classList.contains('hidden'), true);
    pills[0].fire('click');
    assert.equal(app.element('downloadIniBtn').classList.contains('hidden'), false);
    assert.equal(app.element('qualityScoreBadge').classList.contains('hidden'), false);
    assert.equal(app.element('loopbackBadge').classList.contains('hidden'), false);

    // Triggering input invalidates and hides switcher
    app.element('convertForm').fire('input');
    assert.equal(app.element('convertFileSwitcher').classList.contains('hidden'), true);

    // 11. Studio v2 Contracts: EN/FR Switcher, Undo/Redo, Bulk Actions, Packing Visualizer, Batch, Diff, Quality Observatory, Virtual Lab
    app.element('langToggleBtn').fire('click');
    assert.equal(app.element('langToggleBtn').getAttribute('data-lang'), 'fr');
    assert.equal(app.context.localStorage.getItem('webdyn_lang'), 'fr');
    app.element('langToggleBtn').fire('click');
    assert.equal(app.element('langToggleBtn').getAttribute('data-lang'), 'en');

    // Inspector Undo / Redo + Bulk Offset + Live Scorecard + Packing Visualizer
    app.context.fetch = async url => {
        if (url.includes('/inspect')) {
            return response({
                success: true,
                filename: 'INV_Undo_Test.csv',
                manufacturer: 'UndoMfg',
                model: 'M1',
                category: 'Inverter',
                size_kb: 1.0,
                register_count: 2,
                pillars_valid: true,
                scorecard: { grade: 'A', score: 92, dimensions: {}, metrics: { tag_coverage_pct: 100, canonical_tag_pct: 100 } },
                packing_breakdown: {
                    request_count: 1, used_words: 2, gap_words: 0, packing_efficiency_pct: 100.0,
                    blocks: [{ req_index: 1, name: 'Req1', fc: 3, start_addr: 100, end_addr: 101, reg_count: 2, used_words: 2, gap_words: 0, efficiency_pct: 100, gaps: [], variables: [] }]
                },
                registers: [
                    { index: 1, reg_type: '3', address: 100, data_type: 'U16', operation: '', name: 'Power', tag: 'P_AC', factor: '1.000000', offset: '0.000000', unit: 'W', action: '4' },
                    { index: 2, reg_type: '3', address: 101, data_type: 'U16', operation: '', name: 'Voltage', tag: 'U_AC', factor: '0.100000', offset: '0.000000', unit: 'V', action: '4' },
                ],
                csv_content: 'Modbus;Inverter;UndoMfg;M1;;;;;;;\r\n',
            });
        }
        if (url.includes('/companion-ini')) {
            return response({
                success: true, filename: 'INV_Undo_Test.csv', exists: true, ini_filename: 'INV_Undo_Test.ini',
                verified: true, request_count: 1, variable_count: 2, requests: [], omitted_64bit_registers: [],
                packing_breakdown: {
                    request_count: 1, used_words: 2, gap_words: 1, packing_efficiency_pct: 66.7,
                    blocks: [{ req_index: 1, name: 'Req1', fc: 3, start_addr: 100, end_addr: 102, reg_count: 3, used_words: 2, gap_words: 1, efficiency_pct: 66.7, gaps: [{ start_addr: 101, offset: 1, count: 1 }], variables: [] }]
                },
                raw_preview: 'Modbus_RequestsTables={}\n',
            });
        }
        return response({});
    };
    app.element('libraryTableBody').fire('click', {
        target: { closest: sel => sel === '.inspect-lib-btn' ? { getAttribute: attr => attr === 'data-file' ? 'INV_Undo_Test.csv' : null } : null }
    });
    await new Promise(r => setImmediate(r));
    assert.equal(app.element('inspectScorecardBar').classList.contains('hidden'), false);
    assert.match(app.element('inspectScorecardBar').innerHTML, /Grade A/);

    app.element('inspectEditModeBtn').fire('click');
    assert.equal(app.element('inspectBulkBar').classList.contains('hidden'), false);
    assert.equal(app.element('inspectUndoBtn').disabled, true);

    // Apply bulk offset +10 -> shifts addresses 100->110 and 101->111, then Undo restores 100, Redo re-applies 110
    app.element('bulkOffsetInput').value = '10';
    app.element('applyBulkOffsetBtn').fire('click');
    assert.equal(app.element('inspectUndoBtn').disabled, false);
    assert.equal(app.element('inspectTableBody').children[0].querySelector('input[name="address"]').value, '110');
    app.element('inspectUndoBtn').fire('click');
    assert.equal(app.element('inspectTableBody').children[0].querySelector('input[name="address"]').value, '100');
    assert.equal(app.element('inspectRedoBtn').disabled, false);
    app.element('inspectRedoBtn').fire('click');
    assert.equal(app.element('inspectTableBody').children[0].querySelector('input[name="address"]').value, '110');

    // Companion .ini tab renders packing visualizer
    app.element('inspectTabIni').fire('click');
    await new Promise(r => setImmediate(r));
    assert.equal(app.element('inspectIniPackingEfficiencyBadge').textContent, '66.7% packing');
    assert.equal(app.element('inspectIniPackingVisualizer').children.length >= 2, true);

    // Batch Multi-File Compiler UI
    app.element('batchFileInput').fire('change', {
        target: { files: [{ name: 'a.csv', size: 120 }, { name: 'b.csv', size: 240 }] }
    });
    assert.equal(app.element('batchConvertBtn').disabled, false);
    app.context.fetch = async () => response({
        success: true, total_files: 2, succeeded: 2, failed: 0,
        results: [
            { filename: 'a.csv', success: true, is_valid: true, output_filename: 'a_out.csv', register_count: 3, csv_content: 'csv_a', scorecard: { grade: 'A', score: 90 } },
            { filename: 'b.csv', success: true, is_valid: true, output_filename: 'b_out.csv', register_count: 5, csv_content: 'csv_b', scorecard: { grade: 'B', score: 80 } },
        ],
    });
    await app.element('batchConvertBtn').fire('click');
    assert.equal(app.element('batchSummaryBadge').textContent, '2/2 succeeded');
    assert.equal(app.element('batchResultsBody').children.length, 2);

    // Side-by-Side Diff Workbench
    app.element('diffLeftFilenameInput').value = 'left.csv';
    app.element('diffRightFilenameInput').value = 'right.csv';
    app.context.fetch = async () => response({
        success: true, left_label: 'left.csv', right_label: 'right.csv',
        summary: { left_count: 1, right_count: 1, added: 0, removed: 0, modified: 1, unchanged: 0 },
        line_diff: [{ status: 'modified', left: { reg_type: '3', address: '1', name: 'P', data_type: 'U16', factor: '1', unit: 'W' }, right: { reg_type: '3', address: '1', name: 'P', data_type: 'U16', factor: '0.1', unit: 'kW' }, changes: { factor: ['1', '0.1'] } }],
    });
    await app.element('diffCompareBtn').fire('click');
    assert.match(app.element('diffWorkbenchSummary').innerHTML, /~1 modified/);
    assert.equal(app.element('diffWorkbenchTableBody').children.length, 1);

    // Catalog Quality Observatory
    app.context.fetch = async () => response({
        success: true, total_definitions: 2, average_score: 91.5, average_tag_coverage_pct: 85.0,
        grade_distribution: { 'A': 2 },
        entries: [{ filename: 'INV_A.csv', manufacturer: 'Mfg', model: 'A', register_count: 10, score: 92, grade: 'A', tag_coverage_pct: 90, ini_packing_efficiency_pct: 88.0 }],
    });
    await app.element('loadQualityObservatoryBtn').fire('click');
    assert.equal(app.element('qualityObsKpiAvgScore').textContent, '91.5/100');
    assert.equal(app.element('qualityObsTableBody').children.length, 1);

    // Virtual Modbus Lab Tab
    app.context.fetch = async () => response({
        success: true, modes: [{ mode: 'none', label: 'None', description: 'Clean', exception_code: null }]
    });
    app.element('tabBtnLab').fire('click');
    await new Promise(r => setImmediate(r));
    app.element('labFilenameInput').value = 'MET_Shelly_Pro_3EM_Generic.csv';
    app.context.fetch = async () => response({
        success: true, passed: true, host: '127.0.0.1', port: 50200, unit_id: 1,
        csv_signals_verified: 12, ini_signals_verified: 10, fault_mode: 'none',
        fault_events: [], mismatches: [], sample_values: { Power: 123.4 },
    });
    await app.element('labRunBtn').fire('click');
    assert.match(app.element('labStatusBadge').textContent, /Loopback PASS/);
    assert.equal(app.element('labEndpointBadge').textContent, '127.0.0.1:50200 · Unit 1');
}

const timeout = setTimeout(() => {
    console.error('Frontend contracts did not finish');
    process.exitCode = 1;
}, 30000);
main().catch(error => { console.error(error); process.exitCode = 1; }).finally(() => clearTimeout(timeout));
