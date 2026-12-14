// Exercise the real Studio page and its native CSV download in a private Chrome profile.
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { existsSync } from 'node:fs';
import { setTimeout as delay } from 'node:timers/promises';

const [, , port, origin] = process.argv;
assert.match(port, /^\d+$/);
assert.match(origin, /^http:\/\/127\.0\.0\.1:\d+\/?$/);
const local = '127.0.0.1:' + port;
const ready = AbortSignal.timeout(20000);
let page;
while (!page && !ready.aborted) {
    const pages = await fetch('http://' + local + '/json/list', { signal: ready });
    page = (await pages.json()).find(item => item.type === 'page' && item.url === new URL(origin).href);
    if (!page) await delay(50);
}
assert.ok(page, 'Studio tab not found');
assert.equal(new URL(page.webSocketDebuggerUrl).host, local);
const connection = new WebSocket(page.webSocketDebuggerUrl);
await once(connection, 'open', { signal: AbortSignal.timeout(10000) });
let requestId = 0;
async function send(method, params = {}) {
    const id = ++requestId;
    const signal = AbortSignal.timeout(50000);
    connection.send(JSON.stringify({ id, method, params }));
    while (!signal.aborted) {
        const [event] = await once(connection, 'message', { signal });
        const response = JSON.parse(event.data);
        if (response.id !== id) continue;
        assert.equal(response.error, undefined, JSON.stringify(response.error));
        return response.result;
    }
    throw new Error('Browser command timed out: ' + method);
}

async function exerciseStudio() {
    const byId = id => document.getElementById(id);
    const until = async predicate => {
        const end = performance.now() + 15000;
        while (!predicate()) {
            if (performance.now() > end) throw new Error('UI timeout on ' + predicate);
            await new Promise(resolve => setTimeout(resolve, 25));
        }
    };
    const upload = content => {
        const files = new DataTransfer();
        files.items.add(new File([content], 'manual.csv', {type: 'text/csv'}));
        byId('fileInput').files = files.files;
        byId('fileInput').dispatchEvent(new Event('change'));
        byId('convertBtn').click();
    };
    await until(() => document.readyState === 'complete' && byId('convertBtn'));
    byId('themeToggleBtn').click();
    if (!document.body.classList.contains('light-theme')) throw new Error('Light mode unavailable');
    byId('themeToggleBtn').click();
    if (document.body.classList.contains('light-theme')) throw new Error('Dark mode unavailable');
    byId('mfgInput').value = 'Lab';
    byId('modelInput').value = 'PV';
    upload('unreadable table');
    await until(() => !byId('convertErrorBox').classList.contains('hidden'));
    if (!byId('convertErrorMessage').textContent || !byId('downloadBtn').disabled) {
        throw new Error('Invalid conversion state');
    }
    byId('removeFileBtn').click();
    upload('Address,Name,Type,Factor,Unit\n0,Voltage,U16,0.1,V\n');
    await until(() => !byId('resultsSection').classList.contains('hidden'));
    const cells = byId('previewBody').querySelectorAll('tr td');
    if (cells[3].textContent !== '0' || cells[5].textContent !== '0.100000') {
        throw new Error('Wrong address or factor in preview');
    }
    byId('downloadBtn').click();
}

try {
    let downloadStatus;
    connection.addEventListener('message', event => {
        const { method, params } = JSON.parse(event.data);
        if (method === 'Browser.downloadProgress') downloadStatus = params.state;
    });
    await send('Browser.setDownloadBehavior', {
        behavior: 'allow', downloadPath: process.cwd(), eventsEnabled: true,
    });
    while ((await send('Page.getFrameTree')).frameTree.frame.url !== page.url) {
        ready.throwIfAborted();
        await delay(50);
    }
    const result = await send('Runtime.evaluate', {
        expression: '(' + exerciseStudio.toString() + ')()', awaitPromise: true, userGesture: true,
    });
    assert.ok(!result.exceptionDetails, result.exceptionDetails?.exception?.description);
    const end = performance.now() + 15000;
    while (downloadStatus !== 'completed' && performance.now() < end) await delay(50);
    assert.equal(downloadStatus, 'completed');
    assert.ok(existsSync('lab_pv_definition.csv'), 'Browser did not save the requested CSV');
} finally {
    const closed = once(connection, 'close', { signal: AbortSignal.timeout(20000) });
    connection.send(JSON.stringify({ id: ++requestId, method: 'Browser.close' }));
    await closed;
}
