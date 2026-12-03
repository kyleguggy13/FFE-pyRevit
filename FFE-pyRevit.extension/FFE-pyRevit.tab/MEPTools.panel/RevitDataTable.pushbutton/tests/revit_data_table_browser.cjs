// Offline integration test using installed Edge and its DevTools protocol; no npm dependencies.
// Run: node tests/revit_data_table_browser.cjs
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { spawn } = require('node:child_process');
const { randomUUID } = require('node:crypto');

const edge = process.env.EDGE_PATH || 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe';
const support = path.resolve(__dirname, '../support');
const pause = ms => new Promise(resolve => setTimeout(resolve, ms));

async function main() {
  const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'ffe-data-table-'));
  const browser = spawn(edge, ['--headless=new', '--disable-gpu', '--no-first-run',
    '--no-default-browser-check', '--disable-extensions', '--remote-debugging-port=0',
    `--user-data-dir=${profile}`, 'about:blank'], { windowsHide: true, stdio: 'ignore' });
  let socket;
  let command;
  browser.on('error', error => { console.error(error); process.exitCode = 1; });
  try {
    const activePort = path.join(profile, 'DevToolsActivePort');
    for (let attempt = 0; !fs.existsSync(activePort) && attempt < 150; attempt++) await pause(100);
    assert.ok(fs.existsSync(activePort), 'Edge must expose a DevTools endpoint');
    const port = fs.readFileSync(activePort, 'utf8').split('\n')[0];
    const pages = await (await fetch(`http://127.0.0.1:${port}/json/list`)).json();
    socket = new WebSocket(pages.find(page => page.type === 'page').webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
    let serial = 0;
    const pending = new Map();
    const errors = [];
    let interceptedDrag = null;
    socket.onmessage = event => {
      const message = JSON.parse(event.data);
      if (message.method === 'Input.dragIntercepted') interceptedDrag = message.params.data;
      if (message.method === 'Runtime.exceptionThrown') errors.push(message.params.exceptionDetails.text);
      if (message.id && pending.has(message.id)) {
        const { resolve, reject, timer } = pending.get(message.id);
        clearTimeout(timer);
        pending.delete(message.id);
        if (message.error) reject(new Error(message.error.message));
        else resolve(message.result);
      }
    };
    command = (method, params = {}) => new Promise((resolve, reject) => {
      const id = ++serial;
      const timer = setTimeout(() => { pending.delete(id); reject(new Error(`Timed out: ${method}`)); }, 15000);
      pending.set(id, { resolve, reject, timer });
      socket.send(JSON.stringify({ id, method, params }));
    });
    const evaluate = async expression => {
      const result = await command('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true })
        .catch(error => { throw new Error(`${error.message}: ${expression.slice(0, 140)}`); });
      if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
      return result.result.value;
    };
    const waitFor = async expression => {
      for (let attempt = 0; attempt < 150; attempt++) {
        if (await evaluate(expression)) return;
        await pause(50);
      }
      throw new Error(`UI did not settle: ${expression}\n${await evaluate('document.getElementById("status").textContent')}`);
    };
    const grid = 'Tabulator.findTable("#grid")[0]';
    const groupBy = async field => {
      await evaluate('document.getElementById("group-clear").click()');
      if (field) await dragColumn(field, '#group-drop-zone');
    };
    const grouped = 'Array.from(document.querySelectorAll(".group-chip"), chip => chip.dataset.field)';
    const sortPriorities = 'Array.from(document.querySelectorAll("#grid .sort-priority"), number => ({field: number.closest(".tabulator-col").getAttribute("tabulator-field"), priority: number.textContent}))';
    const bands = `${grid}.getColumns(true).filter(column => column.getSubColumns().length).map(column => ({name: column.getDefinition().title, fields: column.getSubColumns().map(child => child.getField())}))`;
    const openColorMenu = async (field, band = false) => {
      await evaluate(`${grid}.getColumn(${JSON.stringify(field)}).scrollTo('center', true)`);
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      const point = await evaluate(`(() => {
        const column = ${band ? `${grid}.getColumns(true).find(column => column.getSubColumns().some(child => child.getField() === ${JSON.stringify(field)}))` : `${grid}.getColumn(${JSON.stringify(field)})`};
        const bounds = column.getElement().querySelector(':scope > .tabulator-col-content').getBoundingClientRect();
        const gridBounds = document.getElementById('grid').getBoundingClientRect();
        return {x:Math.min(bounds.right - 15, Math.max(bounds.left + 15, gridBounds.left + 20)),y:bounds.top + 10};
      })()`);
      await command('Input.dispatchMouseEvent', {type:'mousePressed', ...point, button:'right', buttons:2, clickCount:1});
      await command('Input.dispatchMouseEvent', {type:'mouseReleased', ...point, button:'right', buttons:0, clickCount:1});
      await waitFor('!document.getElementById("header-color-menu").hidden');
    };
    const chooseColor = async (field, color, band = false, apply = true) => {
      await openColorMenu(field, band);
      await evaluate('document.querySelector("#header-color-menu button").click()');
      await waitFor('document.getElementById("header-color-dialog").open');
      await evaluate(`document.getElementById('header-color-input').value = ${JSON.stringify(color)};
        document.querySelector('#header-color-dialog button[value="${apply ? 'apply' : 'cancel'}"]').click()`);
      await waitFor('!document.getElementById("header-color-dialog").open');
      await evaluate('new Promise(resolve => requestAnimationFrame(resolve))');
    };
    const fill = field => evaluate(`getComputedStyle(${grid}.getColumn(${JSON.stringify(field)}).getElement()).backgroundColor`);
    const resetColor = async (field, band = false) => {
      await openColorMenu(field, band);
      await evaluate('document.querySelectorAll("#header-color-menu button")[1].click()');
    };
    const configureHeaders = async (groups, apply = true) => {
      await evaluate(`document.getElementById('column-groups').click();
        while (document.querySelector('.header-group-remove')) document.querySelector('.header-group-remove').click();
        for (const group of ${JSON.stringify(groups)}) {
          document.getElementById('header-group-add').click();
          const index = document.querySelectorAll('#header-group-list fieldset').length - 1;
          const input = document.querySelectorAll('#header-group-list input[type=text]')[index];
          input.value = group.name; input.dispatchEvent(new Event('input', {bubbles:true}));
          for (const field of group.fields) Array.from(document.querySelectorAll('#header-group-list fieldset')[index].querySelectorAll('input[type=checkbox]'))
            .find(checkbox => checkbox.dataset.field === field).click();
        }
        document.getElementById(${JSON.stringify(apply ? 'header-groups-apply' : 'header-groups-cancel')}).click();`);
      await waitFor('!document.getElementById("header-groups-dialog").open');
    };
    const dragColumn = async (field, target, after = true, cancel = false, sourceKind = 'header') => {
      await command('Page.bringToFront');
      await evaluate(`window.__dragTrace = []; if (!window.__dragTraceInstalled) {
        window.__dragTraceInstalled = true;
        for (const type of ['mousedown','mousemove','dragstart','dragend']) window.addEventListener(type, event =>
          window.__dragTrace.push({type, prevented:event.defaultPrevented, tag:event.target.tagName, cls:event.target.className}));
      }`);
      if (sourceKind === 'header' || sourceKind === 'band') await evaluate(`${grid}.getColumn(${JSON.stringify(field)}).scrollTo('center', true)`);
      if (sourceKind === 'band' && target.startsWith('band:')) {
        await evaluate(`${grid}.getColumn(${JSON.stringify(target.slice(5))}).getParentColumn().getSubColumns().filter(column => column.isVisible()).at(${after ? -1 : 0}).scrollTo('center', true)`);
      }
      const source = await evaluate(`(() => {
        const element = ${sourceKind === 'chip' ? `Array.from(document.querySelectorAll('.group-chip')).find(chip => chip.dataset.field === ${JSON.stringify(field)})` : sourceKind === 'band' ? `${grid}.getColumn(${JSON.stringify(field)}).getParentColumn().getElement().querySelector(':scope > .tabulator-col-content')` : `${grid}.getColumn(${JSON.stringify(field)}).getElement()`};
        const bounds = element.getBoundingClientRect();
        const grid = document.getElementById('grid').getBoundingClientRect();
        return {x: Math.min(bounds.right - 15, Math.max(bounds.left + 35, grid.left + 20)), y: bounds.top + bounds.height / 2};
      })()`);
      const destination = await evaluate(`(() => {
        const element = ${target === '#group-drop-zone' ? 'document.getElementById("group-drop-zone")' : target.startsWith('band:') ? `${grid}.getColumn(${JSON.stringify(target.slice(5))}).getParentColumn().getElement().querySelector(':scope > .tabulator-col-content')` : target.startsWith('chip:') ? `Array.from(document.querySelectorAll('.group-chip')).find(chip => chip.dataset.field === ${JSON.stringify(target.slice(5))})` : `${grid}.getColumn(${JSON.stringify(target)}).getElement()`};
        const bounds = element.getBoundingClientRect();
        return {x: bounds.left + bounds.width * ${after ? '0.75' : '0.25'}, y: bounds.top + bounds.height / 2};
      })()`);
      interceptedDrag = null;
      await command('Input.setInterceptDrags', { enabled: true });
      try {
        await command('Input.dispatchMouseEvent', { type: 'mouseMoved', ...source });
        await command('Input.dispatchMouseEvent', { type: 'mousePressed', ...source, button: 'left', buttons: 1, clickCount: 1 });
        await pause(60);
        await command('Input.dispatchMouseEvent', { type: 'mouseMoved', x: source.x + 12, y: source.y, button: 'left', buttons: 1 });
        await pause(20);
        await command('Input.dispatchMouseEvent', { type: 'mouseMoved', x: source.x + 20, y: source.y - 5, button: 'left', buttons: 1 });
        for (let attempt = 0; !interceptedDrag && attempt < 75; attempt++) await pause(20);
        assert.ok(interceptedDrag, `native header drag must start for ${field}: ${JSON.stringify(await evaluate('window.__dragTrace'))}; ${JSON.stringify(source)}; ${await evaluate(`${grid}.getColumn(${JSON.stringify(field)}).getElement().outerHTML.slice(0, 450)`)}`);
        assert.ok(interceptedDrag.items.some(item => item.mimeType === 'application/x-ffe-table-column'));
        if (!cancel) {
          await command('Input.dispatchDragEvent', { type: 'dragEnter', ...destination, data: interceptedDrag });
          await command('Input.dispatchDragEvent', { type: 'dragOver', ...destination, data: interceptedDrag });
          if (target === '#group-drop-zone') {
            assert.equal(await evaluate('document.getElementById("group-drop-zone").classList.contains("group-drop-over")'), sourceKind !== 'band');
          }
          await command('Input.dispatchDragEvent', { type: 'drop', ...destination, data: interceptedDrag });
        } else {
          await command('Input.dispatchDragEvent', { type: 'dragCancel', ...destination, data: interceptedDrag });
        }
      } finally {
        await command('Input.cancelDragging').catch(() => {});
        await command('Input.dispatchMouseEvent', { type: 'mouseReleased', ...destination, button: 'left', buttons: 0, clickCount: 1 });
        await command('Input.setInterceptDrags', { enabled: false });
      }
      await waitFor('!document.querySelector(".column-drag-source")');
    };
    await command('Runtime.enable');
    await command('Page.enable');
    await command('Emulation.setDeviceMetricsOverride', { width: 1160, height: 740, deviceScaleFactor: 1, mobile: false });
    await command('Page.addScriptToEvaluateOnNewDocument', { source: `
      window.__requests = [];
      window.chrome = window.chrome || {};
      window.chrome.webview = {
        postMessage(message) { window.__requests.push(message); },
        addEventListener(type, callback) { window.__hostMessage = data => callback({ data }); }
      };` });
    await command('Page.navigate', { url: pathToFileURL(path.join(support, 'index.html')).href });
    await waitFor('window.__requests.some(message => message.action === "ready")');
    const makeRow = (id, number, phaseId, levelId, elevation, area, name = 'Office') => ({
      id, uniqueId: 'uid-' + id, number, name, phaseId, phase: phaseId === '1' ? 'Existing' : 'New',
      levelId, level: levelId === '10' ? 'Ground' : 'Basement', levelElevation: elevation,
      areaValue: area, areaText: `${area} ft²`, heightValue: 9, heightText: `9' 0"`, warnings: [],
      parameterValues: { 'p-200': area * 10, p201: area === 0 ? null : `Comment ${number}`, p204: '<img src=x onerror="window.injected=true">' },
      parameterTexts: { 'p-200': `${area * 10} CFM`, p201: area === 0 ? '—' : `Comment ${number}`, p204: '<img src=x onerror="window.injected=true">' },
    });
    const snapshot = {
      documentKey: 'model-session', documentTitle: 'Mechanical Model', defaultPhaseId: '2',
      refreshedAt: new Date().toISOString(), skippedCount: 0, issues: [],
      savedTables: [], tableIssues: [], canSaveTables: true,
      spaceGroups: [], groupIssues: [], canEditSpaceGroups: true,
      phases: [{ id: '1', name: 'Existing' }, { id: '2', name: 'New' }],
      levels: [{ id: '10', name: 'Ground', elevation: 0 }, { id: '11', name: 'Basement', elevation: -10 }],
      parameters: [
        { id: '-200', key: 'p-200', name: 'Supply Airflow', dataType: 'Air Flow', storageType: 'Double' },
        { id: '201', key: 'p201', name: 'Comments', dataType: 'Text', storageType: 'String' },
        { id: '202', key: 'p202', name: 'Conditioned', dataType: 'Yes/No', storageType: 'Integer' },
        { id: '203', key: 'p203', name: 'Comments', dataType: 'Text', storageType: 'String' },
        { id: '204', key: 'p204', name: '<img src=x onerror="window.injected=true">', dataType: 'Text', storageType: 'String' },
        { id: '-1006916', key: 'p-1006916', name: 'Level', dataType: 'Element reference', storageType: 'ElementId', baseField: 'level' },
        { id: '-1006901', key: 'p-1006901', name: 'Number', dataType: 'Text', storageType: 'String', baseField: 'number' },
        { id: '-1006900', key: 'p-1006900', name: 'Name', dataType: 'Text', storageType: 'String', baseField: 'name' },
        { id: '-1006902', key: 'p-1006902', name: 'Area', dataType: 'Area', storageType: 'Double', baseField: 'areaValue' },
        { id: '-1006920', key: 'p-1006920', name: 'Unbounded Height', dataType: 'Length', storageType: 'Double', baseField: 'heightValue' },
        { id: '-1012112', key: 'p-1012112', name: 'Phase', dataType: 'Element reference', storageType: 'ElementId', baseField: 'phase' },
      ],
      selectedParameterIds: [],
      rows: [makeRow('9007199254740993', '10', '2', '10', 0, 100),
        makeRow('9007199254740994', '002', '2', '10', 0, 20, '<img src=x onerror="window.injected=true">'),
        makeRow('3', '1', '2', '11', -10, 0), makeRow('4', '1', '1', '10', 0, 50)],
    };
    const deliver = message => evaluate(`window.__hostMessage(${JSON.stringify(message)})`);
    const records = new Map();
    let lastTableRequest = null;
    const copy = value => JSON.parse(JSON.stringify(value));
    const metadata = record => Object.fromEntries(Object.entries(record).filter(([key]) => key !== 'layout'));
    const catalog = () => {
      snapshot.savedTables = Array.from(records.values(), metadata);
      return { savedTables: snapshot.savedTables, tableIssues: snapshot.tableIssues, canSaveTables: snapshot.canSaveTables };
    };
    const respondToTable = async (failure = null, transform = null) => {
      await waitFor(`['loadTable','saveTable','renameTable','deleteTable'].includes(window.__requests.at(-1).action) && window.__requests.at(-1).requestId !== ${JSON.stringify(lastTableRequest)}`);
      const request = await evaluate('window.__requests.at(-1)');
      lastTableRequest = request.requestId;
      const response = { type: 'tableResult', requestId: request.requestId, action: request.action, success: !failure };
      if (failure) {
        await deliver({ ...response, message: failure });
        await waitFor('!document.getElementById("refresh").disabled');
        return request;
      }
      let record = request.tableId ? records.get(request.tableId) : null;
      if (request.action === 'loadTable') {
        assert.ok(!request.tableId || record, 'requested saved table must exist');
        snapshot.selectedParameterIds = record ? record.layout.columns.filter(column => column.field.startsWith('parameterValues.'))
          .map(column => snapshot.parameters.find(parameter => `parameterValues.${parameter.key}` === column.field)?.id).filter(Boolean) : [];
        catalog();
        Object.assign(response, { table: record ? metadata(record) : null, snapshot, layout: record ? copy(record.layout) : null, warnings: [] });
      } else {
        assert.ok(!record || request.revision === record.revision, 'writes must carry the loaded revision');
        if (request.action === 'deleteTable') {
          records.delete(record.id);
          record = null;
        } else if (request.action === 'renameTable') {
          record = { ...record, name: request.name, revision: randomUUID() };
          records.set(record.id, record);
        } else {
          assert.ok(request.layout.columns.every(column => Number.isFinite(column.width) && column.width >= 60 && column.width <= 3000));
          record = { id: record?.id || randomUUID(), revision: randomUUID(), name: request.name,
            modifiedBy: 'Tester', modifiedAt: new Date().toISOString(), layout: copy(request.layout) };
          records.set(record.id, record);
        }
        Object.assign(response, { table: record ? metadata(record) : null, catalog: catalog(), layout: request.layout || null });
      }
      if (transform) transform(response);
      await deliver(response);
      await waitFor(`!document.getElementById("refresh").disabled || (window.__requests.at(-1).requestId && window.__requests.at(-1).requestId !== ${JSON.stringify(request.requestId)})`);
      return { request, record };
    };
    const chooseTable = id => evaluate(`document.getElementById("saved-table").value=${JSON.stringify(id)}; document.getElementById("saved-table").dispatchEvent(new Event("change"))`);
    const nameDialog = async name => {
      await waitFor('document.getElementById("table-dialog").open && !document.getElementById("table-name").disabled');
      await evaluate(`document.getElementById("table-name").value=${JSON.stringify(name)}; document.getElementById("table-dialog-confirm").click()`);
    };
    for (const parameter of snapshot.parameters) {
      parameter.parameterType = parameter.id.startsWith('-') ? 'Built-In'
        : parameter.id === '201' ? 'Shared Parameter' : 'Project Parameter';
    }
    await deliver({ type: 'snapshot', snapshot });
    await waitFor('document.getElementById("counts").textContent.startsWith("3 of 4")');
    // Named groups preserve exact Space identities across edits and overlap.
    await evaluate(`${grid}.selectRow('3')`);
    await evaluate('document.getElementById("space-groups").click()');
    await waitFor('document.getElementById("space-group-dialog").open');
    assert.deepEqual(await evaluate('[...document.querySelectorAll("#space-group-members input:checked")].map(x=>x.value)'), ['uid-3']);
    assert.equal(await evaluate('document.querySelectorAll("#space-group-members img").length'), 0);
    await evaluate('document.getElementById("space-group-select-listed").click()');
    assert.equal(await evaluate('document.querySelectorAll("#space-group-members input:checked").length'), 4);
    await evaluate('document.getElementById("space-group-use-selection").click()');
    assert.equal(await evaluate('document.querySelectorAll("#space-group-members input:checked").length'), 1);
    await evaluate('document.getElementById("space-group-search").value="Existing"; document.getElementById("space-group-search").dispatchEvent(new Event("input")); document.getElementById("space-group-select-listed").click()');
    assert.equal(await evaluate('document.querySelectorAll("#space-group-members input").length'), 1);
    await evaluate('document.getElementById("space-group-clear-listed").click(); document.getElementById("space-group-search").value=""; document.getElementById("space-group-search").dispatchEvent(new Event("input"))');
    assert.equal(await evaluate('document.querySelectorAll("#space-group-members input:checked").length'), 1);
    await evaluate(`document.getElementById("space-group-name").value = "West <img>"; document.getElementById("space-group-name").dispatchEvent(new Event("input")); document.querySelector('#space-group-members input[value="uid-9007199254740993"]').click(); document.getElementById("space-group-save").click()`);
    await waitFor('window.__requests.at(-1).action === "saveSpaceGroup"');
    let groupRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(groupRequest.documentKey, snapshot.documentKey);
    assert.deepEqual(groupRequest.members.slice().sort(), ['uid-3','uid-9007199254740993']);
    assert.equal(await evaluate('document.getElementById("space-group-cancel").disabled'), true);
    await deliver({type:'groupResult',requestId:groupRequest.requestId,success:false,message:'Project metadata is owned.'});
    await waitFor('!document.getElementById("space-group-save").disabled');
    assert.equal(await evaluate('document.getElementById("space-group-name").value'), 'West <img>');
    assert.equal(await evaluate('document.querySelectorAll("#space-group-members input:checked").length'), 2);
    await evaluate('document.getElementById("space-group-save").click()');
    await waitFor('window.__requests.at(-1).requestId !== ' + JSON.stringify(groupRequest.requestId));
    groupRequest = await evaluate('window.__requests.at(-1)');
    const westGroup = {id:randomUUID(),revision:randomUUID(),name:groupRequest.name,members:groupRequest.members};
    snapshot.spaceGroups = [westGroup];
    const groupCatalog = () => ({spaceGroups:snapshot.spaceGroups,groupIssues:[],canEditSpaceGroups:true});
    await deliver({type:'groupResult',requestId:groupRequest.requestId,success:true,group:westGroup,catalog:groupCatalog()});
    await waitFor('document.getElementById("space-group-choice").value === ' + JSON.stringify(westGroup.id));
    await evaluate('document.getElementById("space-group-name").value = "West wing <img>"; document.getElementById("space-group-name").dispatchEvent(new Event("input")); document.getElementById("space-group-save").click()');
    await waitFor('window.__requests.at(-1).requestId !== ' + JSON.stringify(groupRequest.requestId));
    groupRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(groupRequest.groupId, westGroup.id);
    assert.equal(groupRequest.revision, westGroup.revision);
    Object.assign(westGroup, {name:groupRequest.name,revision:randomUUID()});
    await deliver({type:'groupResult',requestId:groupRequest.requestId,success:true,group:westGroup,catalog:groupCatalog()});
    await waitFor('!document.getElementById("space-group-save").disabled');
    await evaluate(`document.getElementById("space-group-choice").value = ""; document.getElementById("space-group-choice").dispatchEvent(new Event("change")); document.getElementById("space-group-name").value = "Offices"; document.getElementById("space-group-name").dispatchEvent(new Event("input")); document.querySelector('#space-group-members input[value="uid-9007199254740994"]').click(); document.getElementById("space-group-save").click()`);
    await waitFor('window.__requests.at(-1).requestId !== ' + JSON.stringify(groupRequest.requestId));
    groupRequest = await evaluate('window.__requests.at(-1)');
    const officeGroup = {id:randomUUID(),revision:randomUUID(),name:groupRequest.name,members:groupRequest.members};
    snapshot.spaceGroups.push(officeGroup);
    await deliver({type:'groupResult',requestId:groupRequest.requestId,success:true,group:officeGroup,catalog:groupCatalog()});
    await waitFor('document.getElementById("space-group-choice").value === ' + JSON.stringify(officeGroup.id));
    await evaluate('document.getElementById("space-group-delete").click()');
    assert.equal(await evaluate('document.getElementById("space-group-delete").textContent'), 'Confirm delete');
    assert.equal(await evaluate('window.__requests.at(-1).action'), 'saveSpaceGroup', 'first delete click only confirms');
    await evaluate('document.getElementById("space-group-cancel").click()');
    await evaluate(`${grid}.deselectRow()`);
    assert.equal(await evaluate('document.getElementById("publish").textContent'), "Sync Spaces\u2026");
    // Only the host supplies collected rows; the browser confirms a frozen review.
    const publishProject = '00000000-0000-4000-8000-000000000002';
    const publishCatalog = {projectId:null, projects:[{id:publishProject,name:'Mechanical <project>'}]};
    await evaluate('document.getElementById("publish").click()');
    await waitFor('window.__requests.at(-1).action === "publishCatalog"');
    let publishRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(await evaluate('document.getElementById("publish-cancel").disabled'), true);
    await deliver({type:'publishResult',requestId:'other-request',success:true,data:publishCatalog});
    assert.equal(await evaluate('document.getElementById("publish-cancel").disabled'), true);
    await deliver({type:'publishResult',action:'publishCatalog',requestId:publishRequest.requestId,success:true,data:publishCatalog});
    await waitFor('!document.getElementById("publish-confirm").disabled');
    assert.equal(await evaluate('document.getElementById("publish-project").selectedOptions[0].textContent'), 'Mechanical <project>');
    assert.equal(await evaluate('document.getElementById("publish-scope").textContent.includes("across every phase and level")'), true);
    assert.equal(await evaluate('document.querySelectorAll("#publish-groups input").length'), 2);
    assert.equal(await evaluate('document.querySelectorAll("#publish-groups img").length'), 0);
    await evaluate('document.getElementById("publish-all-spaces").click()');
    assert.equal(await evaluate('document.getElementById("publish-confirm").disabled'), true, 'empty group scope cannot collect');
    await evaluate('[...document.querySelectorAll("#publish-groups input")].forEach(input=>input.click())');
    await evaluate('document.getElementById("publish-confirm").click()');
    await waitFor('window.__requests.at(-1).action === "publishReview"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(publishRequest.projectId, publishProject);
    assert.deepEqual(publishRequest.groupIds.slice().sort(), [westGroup.id,officeGroup.id].sort());
    assert.equal(publishRequest.spaces, undefined, 'browser does not supply upload rows');
    assert.equal(await evaluate('document.querySelector("#publish-collection-bar").position'), -1);
    assert.equal(await evaluate('document.querySelector("#publish-collection").hidden'), false);
    const progress = {type:'publishProgress', stage:'values', position:2, total:3,
      space:{number:'002', name:'Office <img>', level:'Level 2'}};
    await deliver({...progress, requestId:'other-request'});
    assert.equal(await evaluate('document.querySelector("#publish-collection-bar").position'), -1);
    await deliver({...progress, requestId:publishRequest.requestId});
    await waitFor('document.querySelector("#publish-collection-bar").value > 2');
    assert.equal(await evaluate('document.querySelector("#publish-collection-detail").textContent'),
      'Space 2 of 3 \u00b7 002 \u00b7 Office <img> \u00b7 Level 2');
    assert.equal(await evaluate('document.querySelector("#publish-collection img")'), null);
    await deliver({type:'publishResult',action:'publishReview',requestId:publishRequest.requestId,success:false,message:'Could not collect Spaces.'});
    await waitFor('document.getElementById("publish-error").textContent.includes("Could not collect Spaces")');
    assert.equal(await evaluate('document.querySelector("#publish-collection").hidden'), true);
    assert.equal(await evaluate('document.getElementById("publish-confirm").disabled'), true);
    await evaluate('document.getElementById("publish-reload").click()');
    await waitFor('window.__requests.at(-1).action === "publishCatalog"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    const existingPublishCatalog = {...publishCatalog,projectId:publishProject};
    await deliver({type:'publishResult',action:'publishCatalog',requestId:publishRequest.requestId,success:true,data:existingPublishCatalog});
    await waitFor('!document.getElementById("publish-confirm").disabled');
    assert.equal(await evaluate('document.getElementById("publish-project").disabled'), true, 'bound project stays selected');
    await evaluate('document.getElementById("publish-confirm").click()');
    await waitFor('window.__requests.at(-1).action === "publishReview"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    await deliver({...progress, requestId:publishRequest.requestId});
    await waitFor('document.querySelector("#publish-collection-bar").value > 2');
    await deliver({type:'publishProgress', stage:'preview', requestId:publishRequest.requestId});
    await waitFor('document.querySelector("#publish-collection-bar").position === -1');
    const review = {reviewId:'00000000-0000-4000-8000-000000000009',skippedCount:1,warnings:['Space <unreadable> skipped'],
      scope:{allSpaces:false,groups:[westGroup,officeGroup].map(({id,name})=>({id,name})),excludedCount:1,unavailableCount:0},
      parameterCount:102,unavailableParameterCount:0,
      spaces:Array.from({length:51}, (_, i) => ({uniqueId:'space-'+i,
        number:i ? String(i) : '002',name:'Office <img>',level:'Level 2',area:i ? 120 : 0,ceilingHeight:9,
        parameterCount:2}))};
    await deliver({type:'publishResult',action:'publishReview',requestId:publishRequest.requestId,success:true,data:review});
    await waitFor('!document.getElementById("publish-review").hidden');
    assert.equal(await evaluate('document.querySelector("#publish-collection").hidden'), true);
    assert.equal(await evaluate('document.getElementById("publish-confirm").textContent'), 'Sync Spaces');
    assert.equal(await evaluate('document.querySelectorAll("#publish-changes img").length'), 0, 'model text stays literal');
    assert.deepEqual(await evaluate('[...document.querySelector("#publish-changes tr").cells].map(x=>x.textContent)'), ['002','Office <img>','Level 2','0','9','2 parameters']);
    await evaluate('document.querySelector("#publish-changes summary").click()');
    await waitFor('window.__requests.at(-1).action === "publishParameters"');
    let parameterRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(parameterRequest.reviewId, review.reviewId);
    assert.equal(parameterRequest.uniqueId, review.spaces[0].uniqueId);
    await deliver({type:'publishResult',action:parameterRequest.action,requestId:parameterRequest.requestId,
      success:false,message:'Could not return this row.'});
    await waitFor('document.querySelector("#publish-changes details").textContent.includes("Could not return this row")');
    assert.equal(await evaluate('document.getElementById("publish-confirm").disabled'), false);
    await evaluate('document.querySelector("#publish-changes summary").click()');
    await waitFor('!document.querySelector("#publish-changes details").open');
    await evaluate('document.querySelector("#publish-changes summary").click()');
    await waitFor(`window.__requests.at(-1).requestId !== "${parameterRequest.requestId}"`);
    parameterRequest = await evaluate('window.__requests.at(-1)');
    await deliver({type:'publishResult',action:parameterRequest.action,requestId:parameterRequest.requestId,success:true,
      data:{'Hidden parameter <img>':{v:'<script>literal</script>',s:'<script>literal</script>'},'Unset':{v:null,s:''}}});
    await waitFor('document.querySelector("#publish-changes dl")');
    assert.equal(await evaluate('document.querySelector("#publish-changes dt").textContent'), 'Hidden parameter <img>');
    assert.equal(await evaluate('document.querySelector("#publish-changes dd").textContent'), '<script>literal</script>');
    assert.equal(await evaluate('document.querySelectorAll("#publish-changes img, #publish-changes script").length'), 0);
    assert.ok((await evaluate('document.getElementById("publish-summary").textContent')).includes('102 parameter value'));
    await evaluate('document.querySelector("#publish-changes summary").click()');
    assert.equal(await evaluate('document.querySelectorAll("#publish-changes tr").length'), 50);
    assert.equal(await evaluate('document.getElementById("publish-warnings").textContent'), 'Space <unreadable> skipped');
    assert.equal(await evaluate('document.getElementById("publish-confirm").getBoundingClientRect().bottom < innerHeight'), true, 'sync preview actions remain visible');
    const syncPreviewScreenshot = await command('Page.captureScreenshot', {format:'png'});
    fs.writeFileSync(path.join(profile, 'sync-preview.png'), Buffer.from(syncPreviewScreenshot.data, 'base64'));
    await evaluate('document.getElementById("publish-next").click()');
    assert.equal(await evaluate('document.querySelectorAll("#publish-changes tr").length'), 1);
    assert.equal(await evaluate('document.getElementById("publish-page").textContent'), 'Page 2 of 2');
    await evaluate('document.getElementById("publish-confirm").click()');
    await waitFor('window.__requests.at(-1).action === "publishCommit"');
    const attempted = await evaluate('window.__requests.at(-1)');
    assert.equal(attempted.reviewId, review.reviewId);
    assert.equal(attempted.spaces, undefined);
    assert.equal(await evaluate('document.getElementById("publish-all-spaces").disabled'), true, "review scope is frozen");
    assert.ok((await evaluate('document.getElementById("publish-summary").textContent')).includes("West wing <img>"));
    assert.equal(attempted.selection, undefined);
    assert.equal(attempted.message, undefined);
    await deliver({type:'publishResult',action:'publishCommit',requestId:attempted.requestId,success:false,retry:true,message:'Connection closed.'});
    await waitFor('document.getElementById("publish-confirm").textContent === "Retry sync"');
    assert.equal(await evaluate('document.getElementById("publish-project").disabled'), true);
    await evaluate('document.getElementById("publish-confirm").click()');
    await waitFor('window.__requests.at(-1).requestId !== ' + JSON.stringify(attempted.requestId));
    publishRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(publishRequest.reviewId, attempted.reviewId);
    await deliver({type:'publishResult',action:'publishCommit',requestId:publishRequest.requestId,success:true,
      data:{created:1,updated:2,unchanged:48,chunks:1,parameterCount:102,newlyMissing:[],complete:false}});
    await waitFor('!document.getElementById("publish-dialog").open');
    const syncStatus = await evaluate('document.getElementById("status").textContent');
    assert.ok(syncStatus.includes('1 created, 2 updated, 48 unchanged'));
    assert.ok(syncStatus.includes('102 parameter value(s)') && syncStatus.includes('1 Space(s) skipped'));
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), '');
    // A project connected to another Revit model: replacing it is the user's choice, and Disconnect clears the model's project.
    assert.equal(await evaluate('document.getElementById("publish-disconnect").hidden'), true, 'no saved project, nothing to disconnect');
    await deliver({type:'context',active:true,outdated:false,repositoryBusy:false,connectedProjectId:publishProject});
    await evaluate('document.getElementById("publish").click()');
    await waitFor('window.__requests.at(-1).action === "publishCatalog"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    await deliver({type:'publishResult',action:'publishCatalog',requestId:publishRequest.requestId,success:true,data:existingPublishCatalog});
    await waitFor('!document.getElementById("publish-confirm").disabled');
    assert.equal(await evaluate('document.getElementById("publish-disconnect").hidden'), false);
    await evaluate('document.getElementById("publish-confirm").click()');
    await waitFor('window.__requests.at(-1).action === "publishReview"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    const conflictReview = {...review, reviewId:'00000000-0000-4000-8000-00000000000a', warnings:[], skippedCount:0,
      spaces:review.spaces.slice(0, 2), model:{modelId:'m-1',modelName:'Clinic_MEP <copy>'}, modelConflict:true, unrecordedSpaceCount:0,
      connectedModel:{modelId:'m-0',modelName:'Clinic_MEP <img>',connectedBy:'Another user',connectedAt:'2026-11-30T15:04:05Z'}};
    await deliver({type:'publishResult',action:'publishReview',requestId:publishRequest.requestId,success:true,data:conflictReview});
    await waitFor('!document.getElementById("publish-review").hidden');
    const modelNote = await evaluate('document.getElementById("publish-model-text").textContent');
    assert.ok(modelNote.includes('Clinic_MEP <img>, connected by Another user on 2026-11-30') && modelNote.includes('This model is Clinic_MEP <copy>'), modelNote);
    assert.equal(await evaluate('document.querySelectorAll("#publish-model img").length'), 0, 'model names stay literal');
    assert.equal(await evaluate('document.getElementById("publish-confirm").disabled'), true, 'replacing needs the checkbox');
    fs.writeFileSync(path.join(profile, 'sync-model-conflict.png'), Buffer.from((await command('Page.captureScreenshot', {format:'png'})).data, 'base64'));
    assert.equal(await evaluate('document.getElementById("publish-disconnect").disabled'), true, 'no disconnect during a review');
    await evaluate('document.getElementById("publish-replace-model").click()');
    assert.equal(await evaluate('document.getElementById("publish-confirm").disabled'), false);
    await evaluate('document.getElementById("publish-confirm").click()');
    await waitFor('window.__requests.at(-1).action === "publishCommit"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(publishRequest.replaceModel, true);
    await deliver({type:'publishResult',action:'publishCommit',requestId:publishRequest.requestId,success:true,
      data:{created:2,updated:0,unchanged:0,chunks:1,parameterCount:4,newlyMissing:[],complete:false}});
    await waitFor('!document.getElementById("publish-dialog").open');
    // Loading projects can fail because of the saved project (a copied cloud model); Disconnect is still offered.
    await evaluate('document.getElementById("publish").click()');
    await waitFor('window.__requests.at(-1).action === "publishCatalog"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    await deliver({type:'publishResult',action:'publishCatalog',requestId:publishRequest.requestId,success:false,
      message:'This model is connected to a different Loadwise project than Autodesk Forma.'});
    await waitFor('!document.getElementById("publish-disconnect").disabled');
    await evaluate('document.getElementById("publish-disconnect").click()');
    await waitFor('window.__requests.at(-1).action === "publishDisconnect"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    await deliver({type:'publishResult',action:'publishDisconnect',requestId:publishRequest.requestId,success:true,data:{canceled:true}});
    await waitFor('document.getElementById("status").textContent.includes("Disconnect canceled")');
    await evaluate('document.getElementById("publish-disconnect").click()');
    await waitFor('window.__requests.at(-1).requestId !== ' + JSON.stringify(publishRequest.requestId));
    publishRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(publishRequest.action, 'publishDisconnect');
    await deliver({type:'context',active:true,outdated:false,repositoryBusy:false,connectedProjectId:null});
    await deliver({type:'publishResult',action:'publishDisconnect',requestId:publishRequest.requestId,success:true,data:{projectId:publishProject,released:true}});
    await waitFor('document.getElementById("publish-destination").textContent.includes("Loadwise released the project")');
    assert.equal(await evaluate('document.getElementById("publish-disconnect").hidden'), true);
    assert.equal(await evaluate('document.getElementById("publish-project").options.length'), 0);
    assert.equal(await evaluate('document.getElementById("publish-reload").disabled'), false);
    await evaluate('document.getElementById("publish-cancel").click()');
    await waitFor('!document.getElementById("publish-dialog").open');
    await evaluate('document.getElementById("space-groups").click()');
    await evaluate('document.getElementById("space-group-choice").value=' + JSON.stringify(officeGroup.id) + '; document.getElementById("space-group-choice").dispatchEvent(new Event("change")); document.getElementById("space-group-delete").click(); document.getElementById("space-group-delete").click()');
    await waitFor('window.__requests.at(-1).action === "deleteSpaceGroup"');
    groupRequest = await evaluate('window.__requests.at(-1)');
    assert.equal(groupRequest.groupId, officeGroup.id);
    snapshot.spaceGroups = [westGroup];
    await deliver({type:'groupResult',requestId:groupRequest.requestId,success:true,group:null,catalog:groupCatalog()});
    await waitFor('!document.getElementById("space-group-cancel").disabled');
    assert.equal(await evaluate('document.getElementById("space-group-choice").options.length'), 2);
    await evaluate('document.getElementById("space-group-cancel").click()');
    assert.deepEqual(await evaluate(`${grid}.getRows("active").map(row => row.getData().id)`),
      ['3', '9007199254740994', '9007199254740993'], 'level elevation then natural number ordering');
    assert.equal(await evaluate('document.querySelectorAll("#grid img").length'), 0, 'model text cannot inject markup');
    assert.equal(await evaluate(`${grid}.getColumn("phase").isVisible()`), false);
    assert.equal(await evaluate('Boolean(document.getElementById("group-by") || document.getElementById("document-title"))'), false);
    const originalOrder = await evaluate(`${grid}.getColumns().map(column => column.getField())`);
    const originalSort = await evaluate(`${grid}.getSorters().map(sorter => ({field:sorter.field, dir:sorter.dir}))`);
    assert.deepEqual(await evaluate(sortPriorities), [{field:'level',priority:'1'},{field:'number',priority:'2'}], 'multi-sort badges reflect actual comparator priority');
    await dragColumn('level', '#group-drop-zone');
    assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), 'level');
    assert.equal(await evaluate('document.querySelector(".group-chip-name").textContent'), 'Level');
    assert.equal(await evaluate(`${grid}.getGroups().length`), 2);
    await dragColumn('name', '#group-drop-zone');
    await dragColumn('number', '#group-drop-zone');
    assert.deepEqual(await evaluate(grouped), ['level', 'name', 'number'], 'header drops append nested grouping levels');
    assert.equal(await evaluate('document.querySelectorAll(".group-arrow").length'), 2, 'arrows connect successive hierarchy levels');
    assert.equal(await evaluate(`${grid}.getGroups().every(group => group.getSubGroups().every(child => child.getSubGroups().length > 0))`), true, 'three nested levels reach the leaf groups');
    assert.equal(await evaluate(`${grid}.getGroups()[0].getElement().querySelector('.group-toggle').textContent.startsWith('Level:')`), true);
    assert.equal(await evaluate(`${grid}.getGroups()[0].getSubGroups()[0].getElement().querySelector('.group-toggle').textContent.startsWith('Name:')`), true);
    assert.equal(await evaluate(`${grid}.getGroups()[0].getSubGroups()[0].getSubGroups()[0].getElement().querySelector('.group-toggle').textContent.startsWith('Number:')`), true);
    const hierarchyScreenshot = await command('Page.captureScreenshot', { format: 'png' });
    fs.writeFileSync(path.join(profile, 'grouping-hierarchy.png'), Buffer.from(hierarchyScreenshot.data, 'base64'));
    await dragColumn('level', '#group-drop-zone');
    assert.deepEqual(await evaluate(grouped), ['level', 'name', 'number'], 'repeated header drops never duplicate groups');
    await dragColumn('number', 'chip:level', false, false, 'chip');
    assert.deepEqual(await evaluate(grouped), ['number', 'level', 'name'], 'chip drops reorder the hierarchy');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`), originalOrder, 'chip reordering leaves columns in place');
    await dragColumn('number', 'chip:name', true, true, 'chip');
    assert.deepEqual(await evaluate(grouped), ['number', 'level', 'name'], 'cancelled chip drags preserve hierarchy order');
    await evaluate('document.querySelector(".group-chip").dispatchEvent(new KeyboardEvent("keydown", {key:"ArrowRight", altKey:true, bubbles:true}))');
    assert.deepEqual(await evaluate(grouped), ['level', 'number', 'name'], 'keyboard reordering updates hierarchy');
    await evaluate('document.querySelectorAll(".group-remove")[1].click()');
    assert.deepEqual(await evaluate(grouped), ['level', 'name'], 'removing an inner group preserves the remaining order');
    // Collapsed ancestors must hide leaf rows from keyboard focus/navigation.
    await evaluate(`${grid}.getGroups()[0].hide(); document.getElementById('grid').focus(); document.getElementById('grid').dispatchEvent(new KeyboardEvent('keydown', {key:'Home', bubbles:true}))`);
    assert.equal(await evaluate(`(() => {
      const id = document.getElementById('grid').getAttribute('aria-activedescendant').replace('space-row-', '');
      for (let group = ${grid}.getRow(id).getGroup(); group; group = group.getParentGroup()) if (!group.isVisible()) return false;
      return true;
    })()`), true, 'keyboard navigation skips descendants of collapsed groups');
    await evaluate(`${grid}.getGroups()[0].show(); document.querySelectorAll('.group-remove')[1].click()`);
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`), originalOrder, 'grouping a header never moves it');
    assert.deepEqual(await evaluate(`${grid}.getSorters().map(sorter => ({field:sorter.field, dir:sorter.dir}))`), originalSort, 'dragging does not sort the column');
    await dragColumn('number', '#group-drop-zone', true, true);
    assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), 'level', 'cancelled drags preserve grouping');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`), originalOrder);
    const headerGroups = [{name:'Identity', fields:['level','name']}, {name:'Dimensions', fields:['areaValue','heightValue']}];
    await evaluate(`${grid}.selectRow('9007199254740993')`);
    await configureHeaders(headerGroups);
    assert.deepEqual(await evaluate(bands), headerGroups, 'named native bands contain the chosen leaf columns');
    assert.deepEqual(await evaluate(sortPriorities), [{field:'level',priority:'1'},{field:'number',priority:'2'}], 'rebuilding grouped headers retains priority badges on leaf columns');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`),
      ['level','name','number','areaValue','heightValue','phase'], 'nonadjacent members move together');
    assert.deepEqual(await evaluate(`${grid}.getSelectedData().map(row => row.id)`), ['9007199254740993'], 'applying header bands retains row selection');
    assert.deepEqual(await evaluate(`${grid}.getSorters().map(sorter => ({field:sorter.field,dir:sorter.dir}))`), originalSort, 'applying bands retains sorting');
    const originalBandWidths = await evaluate(`${grid}.getColumns().map(column => ({field:column.getField(),width:column.getWidth()}))`);
    const requestsBeforeColors = await evaluate('window.__requests.length');
    await chooseColor('level', '#abcdef', true);
    assert.equal(await fill('level'), 'rgb(171, 205, 239)', 'group fills color member headers');
    assert.equal(await fill('name'), 'rgb(171, 205, 239)');
    await chooseColor('name', '#123456');
    assert.equal(await fill('name'), 'rgb(18, 52, 86)', 'individual colors override group fills');
    assert.equal(await evaluate(`getComputedStyle(${grid}.getColumn('name').getElement()).color`), 'rgb(255, 255, 255)', 'dark fills use readable text');
    assert.equal(await evaluate(`getComputedStyle(${grid}.getRow('3').getCell('name').getElement()).backgroundColor`), 'rgb(18, 52, 86)', 'fills apply to data cells');
    assert.notEqual(await evaluate(`getComputedStyle(${grid}.getRow('9007199254740993').getCell('name').getElement()).backgroundColor`), 'rgb(18, 52, 86)', 'selection remains visible');
    await chooseColor('name', '#ff0000', false, false);
    assert.equal(await fill('name'), 'rgb(18, 52, 86)', 'Cancel discards draft colors');
    await openColorMenu('name');
    await command('Input.dispatchKeyEvent', {type:'keyDown', key:'Escape', code:'Escape'});
    await command('Input.dispatchKeyEvent', {type:'keyUp', key:'Escape', code:'Escape'});
    assert.equal(await evaluate('document.getElementById("header-color-menu").hidden'), true, 'Escape dismisses the context menu');
    await evaluate('document.getElementById("column-groups").click(); document.getElementById("header-groups-apply").click()');
    assert.equal(await fill('level'), 'rgb(171, 205, 239)', 'editing memberships preserves group colors');
    await deliver({type:'snapshot',snapshot});
    await waitFor('!document.getElementById("column-groups").disabled');
    assert.equal(await fill('name'), 'rgb(18, 52, 86)', 'Refresh preserves individual colors');
    assert.equal(await fill('level'), 'rgb(171, 205, 239)', 'Refresh preserves group colors');
    assert.equal(await evaluate('window.__requests.length'), requestsBeforeColors, 'color edits do not send Revit writes');
    await dragColumn('areaValue', 'band:level', false, false, 'band');
    assert.deepEqual(await evaluate(bands), [headerGroups[1], headerGroups[0]], 'dragging a band title moves the entire group before another band');
    assert.equal(await fill('level'), 'rgb(171, 205, 239)', 'band dragging preserves colors');
    await resetColor('name');
    assert.equal(await fill('name'), 'rgb(171, 205, 239)', 'resetting a column restores its group color');
    await resetColor('level', true);
    assert.notEqual(await fill('name'), 'rgb(171, 205, 239)', 'resetting a group restores the default fill');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`),
      ['areaValue','heightValue','level','name','number','phase'], 'whole-band moves retain contiguous member order');
    assert.deepEqual(await evaluate(`${grid}.getSelectedData().map(row => row.id)`), ['9007199254740993']);
    assert.deepEqual(await evaluate(`${grid}.getSorters().map(sorter => ({field:sorter.field,dir:sorter.dir}))`), originalSort);
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => ({field:column.getField(),width:column.getWidth()})).sort((a,b) => a.field.localeCompare(b.field))`),
      [...originalBandWidths].sort((a,b) => a.field.localeCompare(b.field)), 'band dragging preserves every leaf width');
    await dragColumn('areaValue', 'band:level', true, true, 'band');
    assert.deepEqual(await evaluate(bands), [headerGroups[1], headerGroups[0]], 'cancelled band drags preserve order');
    await dragColumn('areaValue', '#group-drop-zone', true, false, 'band');
    assert.deepEqual(await evaluate(grouped), ['level'], 'whole bands cannot become row grouping fields');
    assert.deepEqual(await evaluate(bands), [headerGroups[1], headerGroups[0]]);
    await dragColumn('areaValue', 'number', true, false, 'band');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`),
      ['level','name','number','areaValue','heightValue','phase'], 'bands can move beside ungrouped columns');
    await dragColumn('areaValue', 'level', false, false, 'band');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`),
      ['areaValue','heightValue','level','name','number','phase'], 'dropping on a grouped leaf moves beside its entire band');
    await dragColumn('areaValue', 'band:level', true, false, 'band');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`),
      ['level','name','areaValue','heightValue','number','phase'], 'after drops place whole groups after the target band');
    await dragColumn('areaValue', 'number', true, false, 'band');
    assert.deepEqual(await evaluate(bands), headerGroups, 'band dragging never transfers leaf membership');
    await evaluate('document.getElementById("column-groups").click()');
    assert.equal(await evaluate(`Array.from(document.querySelectorAll('#header-group-list fieldset')[1].querySelectorAll('input[type=checkbox]')).find(input => input.dataset.field === 'level').disabled`), true, 'a column cannot be assigned to two header bands');
    await evaluate('document.getElementById("header-groups-cancel").click()');
    await configureHeaders([{name:'Discarded', fields:['number']}], false);
    assert.deepEqual(await evaluate(bands), headerGroups, 'Cancel discards the header group draft');
    await groupBy('level');
    await dragColumn('name', 'level', false);
    assert.deepEqual(await evaluate(bands), [{name:'Identity',fields:['name','level']}, headerGroups[1]], 'leaf headers reorder inside their band');
    await dragColumn('number', 'heightValue');
    assert.deepEqual(await evaluate(bands), [{name:'Identity',fields:['name','level']}, {name:'Dimensions',fields:['areaValue','heightValue','number']}], 'cross-band header drops update membership and leaf order together');
    assert.deepEqual(await evaluate(grouped), ['level'], 'header bands and row grouping are independent');
    await deliver({type:'snapshot',snapshot});
    await waitFor('!document.getElementById("column-groups").disabled');
    assert.deepEqual((await evaluate(bands))[1].fields, ['areaValue','heightValue','number'], 'Refresh retains bands');
    await configureHeaders([{name:'Context',fields:['level','phase']}, headerGroups[1]]);
    await dragColumn('level', 'band:areaValue', true, false, 'band');
    assert.deepEqual((await evaluate(bands)).find(group => group.name === 'Context').fields, ['level','phase'], 'hidden members move with their visible band');
    assert.equal(await evaluate(`${grid}.getColumn('phase').isVisible()`), false, 'moving a band does not reveal hidden members');
    const ownBandOrder = await evaluate(`${grid}.getColumns().map(column => column.getField())`);
    await dragColumn('level', 'level', true, false, 'band');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`), ownBandOrder, 'dropping a band on itself is a no-op');
    const unsafeName = '<img src=x onerror="window.injected=true">';
    await configureHeaders([{name:unsafeName,fields:['areaValue','heightValue']}]);
    assert.equal(await evaluate('document.querySelectorAll("#grid img").length'), 0, 'custom header names stay literal text');
    assert.equal((await evaluate(bands))[0].name, unsafeName);
    await configureHeaders([]);
    assert.deepEqual(await evaluate(bands), [], 'removing header groups leaves the leaf columns');
    await groupBy('');
    await evaluate(`${grid}.deselectRow(); for (let i=1; i<${JSON.stringify(originalOrder)}.length; i++) ${grid}.moveColumn(${JSON.stringify(originalOrder)}[i], ${JSON.stringify(originalOrder)}[i-1], true)`);
    await evaluate('document.getElementById("group-clear").click()');
    assert.equal(await evaluate(`${grid}.getGroups().length`), 0);
    assert.equal(await evaluate('!document.querySelector(".group-chip")'), true);
    await dragColumn('number', 'name');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`),
      ['level', 'name', 'number', 'areaValue', 'heightValue', 'phase'], 'native header drops still reorder columns');
    await dragColumn('number', 'level');
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`), originalOrder);
    const clickPoint = await evaluate(`(() => {
      const bounds = ${grid}.getColumn('name').getElement().getBoundingClientRect();
      return {x: bounds.left + 35, y: bounds.top + bounds.height / 2};
    })()`);
    await command('Input.dispatchMouseEvent', { type: 'mousePressed', ...clickPoint, button: 'left', buttons: 1, clickCount: 1 });
    await command('Input.dispatchMouseEvent', { type: 'mouseReleased', ...clickPoint, button: 'left', buttons: 0, clickCount: 1 });
    assert.equal(await evaluate(`${grid}.getSorters()[0].field`), 'name', 'clicking draggable headers still sorts');
    assert.deepEqual(await evaluate(sortPriorities), [], 'single-column sorting has no priority badge');
    const primaryNameOrder = await evaluate(`${grid}.getRows('active').map(row => row.getData().name)`);
    const areaSortPoint = await evaluate(`(() => {
      const bounds = ${grid}.getColumn('areaValue').getElement().getBoundingClientRect();
      return {x: bounds.left + 35, y: bounds.top + bounds.height / 2};
    })()`);
    const ctrlClickArea = async () => {
      await command('Input.dispatchMouseEvent', {type:'mousePressed', ...areaSortPoint, button:'left', buttons:1, clickCount:1, modifiers:2});
      await command('Input.dispatchMouseEvent', {type:'mouseReleased', ...areaSortPoint, button:'left', buttons:0, clickCount:1, modifiers:2});
    };
    await ctrlClickArea();
    assert.deepEqual(await evaluate(sortPriorities), [{field:'name',priority:'1'},{field:'areaValue',priority:'2'}], 'Ctrl+click updates sorting priorities immediately');
    assert.deepEqual(await evaluate(`${grid}.getRows('active').map(row => row.getData().name)`), primaryNameOrder, 'the first selection remains the primary sort');
    assert.deepEqual(await evaluate(`${grid}.getRows('active').filter(row => row.getData().name === 'Office').map(row => row.getData().areaValue)`), [0,100], 'the second selection breaks ties in the first');
    await ctrlClickArea();
    assert.deepEqual(await evaluate(sortPriorities), [{field:'name',priority:'1'},{field:'areaValue',priority:'2'}], 'direction changes retain priority');
    assert.deepEqual(await evaluate(`${grid}.getRows('active').map(row => row.getData().name)`), primaryNameOrder);
    assert.deepEqual(await evaluate(`${grid}.getRows('active').filter(row => row.getData().name === 'Office').map(row => row.getData().areaValue)`), [100,0]);
    const shiftClickNumber = async () => {
      const point = await evaluate(`(() => {
        const bounds = ${grid}.getColumn('number').getElement().getBoundingClientRect();
        return {x: bounds.left + 35, y: bounds.top + bounds.height / 2};
      })()`);
      await command('Input.dispatchMouseEvent', {type:'mousePressed', ...point, button:'left', buttons:1, clickCount:1, modifiers:8});
      await command('Input.dispatchMouseEvent', {type:'mouseReleased', ...point, button:'left', buttons:0, clickCount:1, modifiers:8});
    };
    await shiftClickNumber();
    assert.deepEqual(await evaluate(`${grid}.getSorters().map(sorter => sorter.field)`), ['name','areaValue','number'], 'Shift+click appends the third selection');
    assert.deepEqual(await evaluate(sortPriorities), [{field:'number',priority:'3'},{field:'name',priority:'1'},{field:'areaValue',priority:'2'}]);
    const ctrlClickName = async () => {
      await command('Input.dispatchMouseEvent', {type:'mousePressed', ...clickPoint, button:'left', buttons:1, clickCount:1, modifiers:2});
      await command('Input.dispatchMouseEvent', {type:'mouseReleased', ...clickPoint, button:'left', buttons:0, clickCount:1, modifiers:2});
    };
    await ctrlClickName();
    assert.deepEqual(await evaluate(`${grid}.getSorters().map(sorter => ({field:sorter.field,dir:sorter.dir}))`),
      [{field:'name',dir:'desc'},{field:'areaValue',dir:'desc'},{field:'number',dir:'asc'}], 'changing the first sort direction preserves its original priority');
    assert.deepEqual(await evaluate(sortPriorities), [{field:'number',priority:'3'},{field:'name',priority:'1'},{field:'areaValue',priority:'2'}]);
    await ctrlClickName();
    assert.deepEqual(await evaluate(sortPriorities), [{field:'number',priority:'2'},{field:'areaValue',priority:'1'}], 'removing the primary sort renumbers the remaining selections');
    await ctrlClickArea();
    assert.deepEqual(await evaluate(sortPriorities), [], 'removing the secondary sort clears all badges for the single remaining column');
    await ctrlClickName();
    assert.deepEqual(await evaluate(`${grid}.getSorters().map(sorter => sorter.field)`), ['number','name'], 'a removed column is appended when selected again');
    assert.deepEqual(await evaluate(sortPriorities), [{field:'number',priority:'1'},{field:'name',priority:'2'}]);
    await evaluate(`${grid}.clearSort()`);
    assert.deepEqual(await evaluate(sortPriorities), [], 'cleared sorting leaves no badges');
    await evaluate(`${grid}.setSort(${JSON.stringify(originalSort.map(sorter => ({ column: sorter.field, dir: sorter.dir })))})`);
    assert.deepEqual(await evaluate(sortPriorities), [{field:'level',priority:'1'},{field:'number',priority:'2'}]);
    const widthBeforeResize = await evaluate(`${grid}.getColumn('number').getWidth()`);
    const resizePoint = await evaluate(`(() => {
      const handle = ${grid}.getColumn('number').getElement().nextElementSibling;
      if (!handle.classList.contains('tabulator-col-resize-handle')) throw new Error('Expected resize handle');
      const bounds = handle.getBoundingClientRect();
      return {x: bounds.left + bounds.width / 2, y: bounds.top + bounds.height / 2};
    })()`);
    await command('Input.dispatchMouseEvent', { type: 'mouseMoved', ...resizePoint });
    await command('Input.dispatchMouseEvent', { type: 'mousePressed', ...resizePoint, button: 'left', buttons: 1, clickCount: 1 });
    await command('Input.dispatchMouseEvent', { type: 'mouseMoved', x: resizePoint.x + 40, y: resizePoint.y, button: 'left', buttons: 1 });
    await command('Input.dispatchMouseEvent', { type: 'mouseReleased', x: resizePoint.x + 40, y: resizePoint.y, button: 'left', buttons: 0, clickCount: 1 });
    assert.equal(await evaluate(`${grid}.getColumn('number').getWidth()`), widthBeforeResize + 40, 'edge dragging still resizes');
    assert.equal(await evaluate('Boolean(document.querySelector(".column-drag-source"))'), false, 'resizing does not start header dragging');
    assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), '', 'resizing does not group');
    await evaluate(`${grid}.getColumn('number').setWidth(${widthBeforeResize})`);
    for (const field of ['level', 'number', 'name', 'areaValue', 'heightValue']) {
      await groupBy(field);
      assert.equal(await evaluate(`${grid}.getGroups().reduce((count, group) => count + group.getRows().length, 0)`), 3,
        `all Spaces are present when grouping by ${field}`);
    }
    await groupBy('name');
    assert.equal(await evaluate('document.querySelectorAll("#grid img").length'), 0, 'group labels cannot inject HTML');
    await groupBy('level');
    await evaluate(`${grid}.getGroups()[0].show(); ${grid}.getGroups()[0].getElement().querySelector('.group-toggle').click()`);
    await waitFor(`!${grid}.getGroups()[0].isVisible()`);
    assert.equal(await evaluate(`${grid}.getGroups()[0].isVisible()`), false, 'group header collapses its rows');
    assert.equal(await evaluate(`${grid}.getGroups()[0].getElement().querySelector('.group-toggle').getAttribute('aria-expanded')`), 'false');
    await evaluate(`${grid}.getGroups()[0].getElement().querySelector('.group-toggle').click()`);
    await waitFor(`${grid}.getGroups()[0].isVisible()`);
    assert.equal(await evaluate(`${grid}.getGroups()[0].isVisible()`), true);
    await evaluate(`${grid}.setSort("areaValue", "asc")`);
    assert.deepEqual(await evaluate(`${grid}.getRows("active").map(row => row.getData().areaValue)`), [0, 20, 100]);
    await evaluate(`${grid}.selectRow("9007199254740994"); document.getElementById("select-revit").click()`);
    assert.deepEqual(await evaluate('window.__requests.at(-1).elementIds'), ['9007199254740994']);
    await deliver({ type: 'result', kind: 'success', message: 'Selected 1 Space.' });
    await deliver({ type: 'context', active: true, outdated: true });
    await waitFor('document.getElementById("context").textContent.includes("Out of date")');
    assert.equal(await evaluate(`${grid}.getDataCount()`), 4, 'stale notification leaves displayed data intact');
    await evaluate('document.getElementById("refresh").click()');
    snapshot.rows[0].areaValue = 200;
    await deliver({ type: 'snapshot', snapshot });
    await deliver({ type: 'context', active: true, outdated: false });
    await deliver({ type: 'result', kind: 'success', message: 'Refreshed.' });
    await waitFor('!document.getElementById("refresh").disabled');
    assert.deepEqual(await evaluate(`${grid}.getSelectedData().map(row => row.id)`), ['9007199254740994']);
    assert.equal(await evaluate(`${grid}.getSorters()[0].field`), 'areaValue', 'refresh retains sorting');
    assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), 'level', 'refresh retains grouping');
    assert.equal(await evaluate(`${grid}.getGroups().length`), 2);
    await groupBy('');
    assert.equal(await evaluate(`${grid}.getGroups().length`), 0, 'None restores the flat table');
    await deliver({ type: 'context', active: false, outdated: false });
    await waitFor('document.getElementById("select-revit").disabled');
    assert.equal(await evaluate('document.getElementById("refresh").disabled'), true);
    await deliver({ type: 'context', active: true, outdated: false });
    await waitFor('!document.getElementById("refresh").disabled');
    await evaluate('document.getElementById("phase").value = "all"; document.getElementById("phase").dispatchEvent(new Event("change"))');
    assert.equal(await evaluate(`${grid}.getColumn("phase").isVisible()`), true);
    assert.equal(await evaluate(`${grid}.getDataCount("active")`), 4);
    await groupBy('phase');
    assert.equal(await evaluate(`${grid}.getGroups().length`), 2, 'visible Phase is available for grouping');
    await evaluate('document.getElementById("search").value = "nonexistent"; document.getElementById("search").dispatchEvent(new Event("input"))');
    assert.equal(await evaluate(`${grid}.getDataCount("active")`), 0);
    assert.equal(await evaluate(`${grid}.getSelectedData().length`), 0, 'hidden rows cannot remain selected for navigation');
    await evaluate('document.getElementById("clear-filters").click(); document.getElementById("grid").focus(); document.getElementById("grid").dispatchEvent(new KeyboardEvent("keydown", {key:"ArrowDown"})); document.getElementById("grid").dispatchEvent(new KeyboardEvent("keydown", {key:" "}))');
    assert.equal(await evaluate(`${grid}.getSelectedData().length`), 1, 'keyboard row selection');
    assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), '', 'hiding a grouped Phase clears grouping');

    // The parameter window changes drafts until Apply requests a new API snapshot.
    await evaluate('document.getElementById("parameters").click()');
    assert.equal(await evaluate('document.getElementById("parameter-dialog").open'), true);
    assert.equal(await evaluate('document.activeElement.id'), 'parameter-search');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 11);
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("#parameter-list input:checked"), checkbox => checkbox.dataset.parameterId)'),
      ['-1006916', '-1006901', '-1006900', '-1006902', '-1006920'], 'starter columns are already checked');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list input:checked:disabled").length'), 5, 'starter columns remain fixed');
    assert.equal(await evaluate(`document.querySelector('[data-parameter-id="-1012112"]').checked`), false, 'hidden Phase column is not checked');
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".parameter-list thead th"), cell => cell.textContent.trim())'),
      ['', 'Parameter name', 'Data type', 'Parameter type']);
    assert.equal(await evaluate(`document.querySelector('[data-parameter-id="201"]').closest("tr").lastElementChild.textContent`), 'Shared Parameter');
    assert.equal(await evaluate(`document.querySelector('[data-parameter-id="203"]').closest("tr").lastElementChild.textContent`), 'Project Parameter');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list small").length'), 2, 'duplicate names have distinct IDs');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list img").length'), 0);
    await evaluate('document.getElementById("parameter-checked-only").click()');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 5, 'checked-only includes locked starter parameters');
    assert.equal(await evaluate('Array.from(document.querySelectorAll("#parameter-list .parameter-origin")).every(cell => cell.textContent === "Built-In")'), true);
    await evaluate('document.getElementById("parameter-search").value="shared parameter"; document.getElementById("parameter-search").dispatchEvent(new Event("input"))');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 0, 'search intersects checked-only');
    await evaluate('document.getElementById("parameter-checked-only").click()');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 1, 'search includes parameter origin');
    await evaluate(`document.querySelector('[data-parameter-id="201"]').click(); document.getElementById("parameter-checked-only").click()`);
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 1);
    await evaluate(`document.querySelector('[data-parameter-id="201"]').click()`);
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 0, 'unchecking immediately removes the row');
    assert.equal(await evaluate('document.getElementById("parameters-empty").hidden'), false);
    await evaluate('document.getElementById("parameter-search").value=""; document.getElementById("parameter-search").dispatchEvent(new Event("input")); document.getElementById("parameter-checked-only").click()');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 11, 'toggle does not alter draft selections');
    const beforeCancel = await evaluate('window.__requests.length');
    await evaluate(`document.querySelector('[data-parameter-id="201"]').click(); document.getElementById("parameter-cancel").click(); document.getElementById("parameters").click()`);
    assert.equal(await evaluate('window.__requests.length'), beforeCancel, 'Cancel never requests a model refresh');
    assert.equal(await evaluate(`document.querySelector('[data-parameter-id="201"]').checked`), false);
    await evaluate('document.getElementById("parameter-search").value="air flow"; document.getElementById("parameter-search").dispatchEvent(new Event("input"))');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 1, 'search matches data type');
    await evaluate(`document.getElementById("parameters-all").click(); document.getElementById("parameter-search").value=""; document.getElementById("parameter-search").dispatchEvent(new Event("input")); document.querySelector('[data-parameter-id="201"]').click(); document.querySelector('[data-parameter-id="204"]').click(); document.getElementById("parameter-apply").click()`);
    assert.deepEqual(await evaluate('window.__requests.at(-1).parameterIds'), ['-200', '201', '204']);
    snapshot.selectedParameterIds = ['-200', '201', '204'];
    await deliver({ type: 'snapshot', snapshot });
    await deliver({ type: 'result', kind: 'success', message: 'Parameters loaded.' });
    await waitFor('!document.getElementById("refresh").disabled');
    assert.equal(await evaluate(`${grid}.getColumns().filter(column => column.getField().startsWith("parameterValues.")).length`), 3);
    assert.equal(await evaluate('document.querySelectorAll("#grid img").length'), 0, 'parameter names and values cannot inject HTML');
    for (const field of ['parameterValues.p-200', 'parameterValues.p201', 'parameterValues.p204']) {
      await groupBy('');
      await dragColumn(field, '#group-drop-zone');
      assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), field, 'added parameter headers can be dropped for grouping');
      assert.equal(await evaluate(`${grid}.getGroups().reduce((count, group) => count + group.getRows().length, 0)`), 3);
    }
    assert.equal(await evaluate('document.querySelectorAll("#grid img").length'), 0, 'parameter group labels stay plain text');
    await groupBy('parameterValues.p201');
    assert.equal(await evaluate('Array.from(document.querySelectorAll(".group-toggle")).some(header => header.textContent.includes("No value"))'), true);
    await groupBy('parameterValues.p-200');
    assert.equal(await evaluate('Array.from(document.querySelectorAll(".group-toggle")).some(header => header.textContent.includes("0 CFM"))'), true);
    await evaluate(`${grid}.setSort("parameterValues.p-200", "asc")`);
    assert.deepEqual(await evaluate(`${grid}.getRows("active").map(row => row.getData().parameterValues["p-200"])`), [0, 200, 1000]);
    assert.equal(await evaluate(`${grid}.getRow("9007199254740994").getCell("parameterValues.p-200").getElement().textContent`), '200 CFM');
    await evaluate('document.getElementById("refresh").click()');
    await deliver({ type: 'snapshot', snapshot });
    await deliver({ type: 'result', kind: 'success', message: 'Refreshed.' });
    await waitFor('!document.getElementById("refresh").disabled');
    assert.equal(await evaluate(`${grid}.getSorters()[0].field`), 'parameterValues.p-200');
    assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), 'parameterValues.p-200');
    await evaluate('document.getElementById("parameters").click()');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list input:checked").length'), 8, 'reopening checks starter and applied columns');
    await evaluate('document.getElementById("parameter-checked-only").click()');
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 8, 'checked-only includes applied extra columns');
    await evaluate(`document.querySelector('[data-parameter-id="201"]').click()`);
    assert.equal(await evaluate('document.querySelectorAll("#parameter-list tr").length'), 7);
    await evaluate(`document.getElementById("parameter-checked-only").click(); document.querySelector('[data-parameter-id="201"]').click()`);
    await deliver({ type: 'context', active: false, outdated: false });
    await waitFor('document.getElementById("parameter-apply").disabled');
    await deliver({ type: 'context', active: true, outdated: false });
    await waitFor('!document.getElementById("parameter-apply").disabled');
    const pickerScreenshot = await command('Page.captureScreenshot', { format: 'png' });
    fs.writeFileSync(path.join(profile, 'parameters-picker.png'), Buffer.from(pickerScreenshot.data, 'base64'));
    await evaluate('document.querySelectorAll("#parameter-list input:checked").forEach(checkbox => checkbox.click()); document.getElementById("parameter-apply").click()');
    snapshot.selectedParameterIds = [];
    await deliver({ type: 'snapshot', snapshot });
    await deliver({ type: 'result', kind: 'success', message: 'Parameters removed.' });
    await waitFor('!document.getElementById("refresh").disabled');
    assert.equal(await evaluate(`${grid}.getColumns().filter(column => column.getField().startsWith("parameterValues.")).length`), 0);
    assert.ok(await evaluate(`${grid}.getSorters().every(sorter => !sorter.field.startsWith("parameterValues."))`), 'removed columns cannot leave stale sorting');
    assert.equal(await evaluate('document.querySelector(".group-chip")?.dataset.field || ""'), '', 'removing a grouped parameter restores the flat table');
    assert.equal(await evaluate(`${grid}.getGroups().length`), 0);
    await evaluate('document.getElementById("phase").value="all"; document.getElementById("phase").dispatchEvent(new Event("change")); document.getElementById("parameters").click()');
    assert.equal(await evaluate(`document.querySelector('[data-parameter-id="-1012112"]').checked`), true, 'visible Phase column is checked');
    await evaluate('document.getElementById("parameter-cancel").click(); document.getElementById("clear-filters").click()');
    await groupBy('level');
    await evaluate('document.getElementById("phase").value="all"; document.getElementById("phase").dispatchEvent(new Event("change"))');
    await dragColumn('phase', '#group-drop-zone');
    await dragColumn('name', '#group-drop-zone');
    assert.deepEqual(await evaluate(grouped), ['level', 'phase', 'name'], 'header drops append grouping levels');
    await evaluate('document.getElementById("clear-filters").click()');
    assert.deepEqual(await evaluate(grouped), ['level', 'name'], 'hiding Phase removes only that level');
    await groupBy('');

    // Save complete views, resolve unsaved changes, and simulate the model-backed bridge.
    snapshot.selectedParameterIds = ['-200', '201'];
    await deliver({ type: 'snapshot', snapshot });
    await waitFor(`${grid}.getColumns().some(column => column.getField() === 'parameterValues.p201')`);
    await groupBy('level');
    await dragColumn('parameterValues.p201', '#group-drop-zone');
    await dragColumn('name', '#group-drop-zone');
    await configureHeaders([{name:'Notes',fields:['name','parameterValues.p201']}, {name:'Airflow',fields:['parameterValues.p-200']}]);
    snapshot.selectedParameterIds = ['-200'];
    await deliver({ type: 'snapshot', snapshot });
    await waitFor(`!${grid}.getColumns().some(column => column.getField() === 'parameterValues.p201')`);
    assert.deepEqual(await evaluate(grouped), ['level', 'name'], 'removing a parameter retains other hierarchy levels');
    assert.deepEqual(await evaluate(bands), [{name:'Notes',fields:['name']}, {name:'Airflow',fields:['parameterValues.p-200']}], 'parameter removal prunes just its band membership');
    snapshot.selectedParameterIds = ['-200', '201'];
    await deliver({ type: 'snapshot', snapshot });
    await waitFor(`${grid}.getColumns().some(column => column.getField() === 'parameterValues.p201')`);
    await configureHeaders([]);
    await groupBy('');
    await evaluate(`${grid}.moveColumn('parameterValues.p201', 'name', true); ${grid}.getColumn('name').setWidth(245)`);
    await evaluate('document.getElementById("phase").value="all"; document.getElementById("phase").dispatchEvent(new Event("change")); document.getElementById("level").value="10"; document.getElementById("level").dispatchEvent(new Event("change")); document.getElementById("search").value="Office"; document.getElementById("search").dispatchEvent(new Event("input"))');
    await dragColumn('level', '#group-drop-zone');
    await dragColumn('parameterValues.p-200', '#group-drop-zone');
    const savedBands = [{name:'Dimensions',fields:['areaValue','heightValue']},
      {name:'Ventilation',fields:['parameterValues.p201','parameterValues.p-200']}];
    await configureHeaders(savedBands);
    await dragColumn('areaValue', 'band:parameterValues.p201', false, false, 'band');
    assert.deepEqual((await evaluate(bands)).map(group => group.name), ['Dimensions','Ventilation'], 'whole-band drag order is the saved working order');
    const appliedSavedBands = await evaluate(bands);
    await chooseColor('parameterValues.p-200', '#123456');
    await chooseColor('areaValue', '#abcdef', true);
    await evaluate(`${grid}.setSort([{column:'number',dir:'asc'},{column:'parameterValues.p-200',dir:'desc'}])`);
    const bandsScreenshot = await command('Page.captureScreenshot', {format:'png'});
    fs.writeFileSync(path.join(profile, 'column-header-groups.png'), Buffer.from(bandsScreenshot.data, 'base64'));
    await evaluate('document.getElementById("table-save-as").click()');
    await nameDialog('Ventilation Review');
    const firstSave = await respondToTable();
    const firstId = firstSave.record.id;
    assert.equal(firstSave.request.layout.columns.find(column => column.field === 'parameterValues.p-200').color, '#123456', 'saving captures colors on added parameters');
    assert.deepEqual(firstSave.request.layout.filters, { phase: 'all', level: '10', query: 'Office' });
    assert.deepEqual(firstSave.request.layout.groupFields, ['level', 'parameterValues.p-200']);
    assert.deepEqual(firstSave.request.layout.headerGroups, appliedSavedBands.map(group =>
      group.name === 'Dimensions' ? {...group, color:'#abcdef'} : group), 'saving includes header names, memberships, and group colors');
    assert.equal(await evaluate('document.getElementById("saved-table").value'), firstId);
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), '');
    await chooseColor('parameterValues.p-200', '#abcdef');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), 'Unsaved changes', 'a color-only edit marks the table dirty');
    await chooseColor('parameterValues.p-200', '#123456');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), '', 'restoring a saved color clears dirty state');
    await dragColumn('areaValue', 'band:parameterValues.p201', true, true, 'band');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), '', 'a cancelled band drag leaves a saved view clean');
    await dragColumn('areaValue', 'band:parameterValues.p201', true, false, 'band');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), 'Unsaved changes', 'a whole-band reorder marks a saved view dirty');
    await dragColumn('areaValue', 'band:parameterValues.p201', false, false, 'band');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), '', 'moving a band back restores the saved layout');
    await configureHeaders(appliedSavedBands.map((group,index) => ({...group,name:index ? group.name : 'Renamed band'})));
    await chooseColor('areaValue', '#abcdef', true);
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), 'Unsaved changes', 'a band rename alone marks the view dirty');
    await configureHeaders(appliedSavedBands);
    await chooseColor('areaValue', '#abcdef', true);
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), '', 'restoring just the band name restores the saved layout');
    await evaluate('document.getElementById("search").value="Changed working view"; document.getElementById("search").dispatchEvent(new Event("input"))');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), 'Unsaved changes');
    await chooseTable('');
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-cancel").click()');
    assert.equal(await evaluate('document.getElementById("saved-table").value'), firstId);
    assert.equal(await evaluate('document.getElementById("search").value'), 'Changed working view');
    await chooseTable('');
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-discard").click()');
    await respondToTable();
    assert.equal(await evaluate('document.getElementById("saved-table").value'), '');
    assert.equal(await evaluate('document.getElementById("search").value'), '');
    snapshot.rows[0].parameterValues['p-200'] = 1500;
    snapshot.rows[0].parameterTexts['p-200'] = '1500 CFM';
    await chooseTable(firstId);
    await respondToTable();
    assert.deepEqual(await evaluate(`${grid}.getColumns().map(column => column.getField())`), firstSave.request.layout.columns.map(column => column.field));
    assert.equal(await evaluate(`${grid}.getColumn('name').getWidth()`), 245);
    assert.equal(await evaluate('document.getElementById("phase").value'), 'all');
    assert.equal(await evaluate('document.getElementById("level").value'), '10');
    assert.equal(await evaluate('document.getElementById("search").value'), 'Office');
    assert.deepEqual(await evaluate(grouped), ['level', 'parameterValues.p-200'], 'saved definitions restore hierarchy order');
    assert.deepEqual(await evaluate(bands), appliedSavedBands, 'reopening restores named header bands and dynamic members');
    assert.equal(await fill('parameterValues.p-200'), 'rgb(18, 52, 86)', 'reopening restores saved parameter colors');
    assert.equal(await fill('areaValue'), 'rgb(171, 205, 239)', 'reopening restores saved group colors');
    assert.deepEqual((await evaluate(sortPriorities)).sort((a,b) => a.field.localeCompare(b.field)),
      [{field:'number',priority:'1'},{field:'parameterValues.p-200',priority:'2'}], 'saved-table restoration recreates dynamic column sort priorities');
    assert.equal(await evaluate(`${grid}.getRow('9007199254740993').getCell('parameterValues.p-200').getElement().textContent`), '1500 CFM', 'opening a definition reads current values');
    await evaluate('document.getElementById("table-save-as").click()');
    await nameDialog('Ventilation copy');
    const secondSave = await respondToTable();
    assert.notEqual(firstId, secondSave.record.id);
    await evaluate('document.getElementById("search").value="draft"; document.getElementById("search").dispatchEvent(new Event("input")); document.getElementById("table-rename").click()');
    await nameDialog('Renamed copy');
    await respondToTable();
    assert.equal(await evaluate('document.getElementById("search").value'), 'draft', 'rename preserves unsaved layout changes');
    assert.equal(records.get(secondSave.record.id).layout.filters.query, 'Office', 'rename does not save the draft layout');
    records.get(secondSave.record.id).revision = randomUUID(); // A teammate saved a newer definition.
    await evaluate('document.getElementById("table-save").click()');
    await respondToTable('This saved table has a newer revision. Your changes have been retained.');
    assert.equal(await evaluate('document.getElementById("search").value'), 'draft');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), 'Unsaved changes');
    await evaluate('document.getElementById("table-reopen").click()');
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-discard").click()');
    const reopened = await respondToTable();
    assert.equal(reopened.record.revision, records.get(secondSave.record.id).revision);
    assert.equal(await evaluate('document.getElementById("search").value'), 'Office', 'Reopen explicitly replaces the working settings');
    await evaluate('document.getElementById("search").value="draft"; document.getElementById("search").dispatchEvent(new Event("input"))');
    await deliver({ type: 'closeRequest' });
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-cancel").click()');
    await deliver({ type: 'closeRequest' });
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-confirm").click()');
    await respondToTable('Another user owns this saved table. Your changes have been retained.');
    assert.notEqual(await evaluate('window.__requests.at(-1).action'), 'closeWindow', 'failed save cannot close the window');
    await deliver({ type: 'closeRequest' });
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-discard").click()');
    await waitFor('window.__requests.at(-1).action === "closeWindow"');
    await chooseTable('');
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-discard").click()');
    await respondToTable();
    await evaluate(`${grid}.getColumn('name').setWidth(260)`);
    await chooseTable(firstId);
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-confirm").click()');
    await nameDialog('Renamed copy'); // Names can collide; the picker must still distinguish definitions.
    await respondToTable();
    await respondToTable(); // Successful save continues the original switch request.
    assert.equal(await evaluate('document.getElementById("saved-table").value'), firstId);
    const duplicateLabels = await evaluate('Array.from(document.getElementById("saved-table").options).filter(option => option.textContent.startsWith("Renamed copy")).map(option => option.textContent)');
    assert.equal(duplicateLabels.length, 2);
    assert.equal(new Set(duplicateLabels).size, 2, 'same-named tables have distinct labels');
    await evaluate('document.getElementById("table-delete").click()');
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-confirm").click()');
    await respondToTable();
    assert.equal(records.has(firstId), false);
    assert.equal(await evaluate('document.getElementById("saved-table").value'), '');
    assert.equal(await evaluate(`${grid}.getColumns().filter(column => column.getField().startsWith('parameterValues.')).length`), 2, 'deleting a definition retains the working view');
    snapshot.canSaveTables = false;
    await deliver({ type: 'snapshot', snapshot });
    await waitFor('document.getElementById("table-save-as").disabled');
    assert.equal(await evaluate('document.getElementById("saved-table").disabled'), false, 'read-only models can load saved definitions');
    await chooseTable(secondSave.record.id);
    await waitFor('document.getElementById("table-dialog").open');
    assert.equal(await evaluate('document.getElementById("table-dialog-confirm").disabled'), true, 'read-only dirty prompt cannot save');
    await evaluate('document.getElementById("table-dialog-discard").click()');
    await respondToTable();
    snapshot.canSaveTables = true;
    await deliver({ type: 'snapshot', snapshot });
    await chooseTable('');
    await respondToTable();
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), '');
    await chooseTable(secondSave.record.id);
    await respondToTable(null, response => {
      response.snapshot = copy(response.snapshot);
      response.snapshot.selectedParameterIds = ['-200'];
      response.layout.columns = response.layout.columns.filter(column => column.field !== 'parameterValues.p201');
      response.layout.sorters = response.layout.sorters.filter(sorter => sorter.field !== 'parameterValues.p201');
      response.warnings = ['Unavailable column: Comments'];
    });
    assert.equal(await evaluate('document.getElementById("table-note").textContent.includes("Unavailable column")'), true);
    assert.equal(await evaluate(`${grid}.getColumns().some(column => column.getField() === 'parameterValues.p201')`), false);
    assert.ok(records.get(secondSave.record.id).layout.columns.some(column => column.field === 'parameterValues.p201'), 'loading missing columns never rewrites the definition');
    assert.equal(await evaluate('document.getElementById("table-dirty").textContent'), 'Unsaved changes', 'partial restoration needs an explicit save to update the definition');
    await chooseTable('');
    await waitFor('document.getElementById("table-dialog").open');
    await evaluate('document.getElementById("table-dialog-discard").click()');
    await respondToTable();

    // Exercise the real virtual DOM with thousands of rows, not just the pure model.
    await groupBy('heightValue');
    snapshot.rows = Array.from({ length: 6000 }, (_, index) =>
      makeRow(String(index + 100), String(index + 1), '2', '10', 0, index));
    const started = Date.now();
    await deliver({ type: 'snapshot', snapshot });
    await waitFor('document.getElementById("counts").textContent.startsWith("6000 of 6000")');
    assert.ok(await evaluate('document.querySelectorAll(".tabulator-row").length < 200'), 'rows must be virtualized');
    assert.equal(await evaluate(`${grid}.getGroups()[0].getRows().length`), 6000, 'large datasets remain grouped');
    const largeTableMs = Date.now() - started;
    const screenshot = await command('Page.captureScreenshot', { format: 'png' });
    const screenshotPath = path.join(profile, 'spaces-table.png');
    fs.writeFileSync(screenshotPath, Buffer.from(screenshot.data, 'base64'));
    await command('Emulation.setDeviceMetricsOverride', { width: 760, height: 480, deviceScaleFactor: 1, mobile: false });
    for (const field of ['level', 'name']) await dragColumn(field, '#group-drop-zone');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    const bounds = await evaluate('({gridBottom: document.getElementById("grid").getBoundingClientRect().bottom, gridHeight: document.getElementById("grid").getBoundingClientRect().height, footerTop: document.querySelector("footer").getBoundingClientRect().top})');
    assert.ok(bounds.gridHeight >= 100 && bounds.gridBottom <= bounds.footerTop, 'minimum window size keeps grid and footer usable');
    await evaluate('document.getElementById("parameters").click()');
    assert.equal(await evaluate('document.getElementById("parameter-apply").getBoundingClientRect().bottom < innerHeight'), true, 'parameter actions fit the minimum window');
    await evaluate('document.getElementById("parameter-cancel").click()');
    await evaluate('document.getElementById("column-groups").click(); document.getElementById("header-group-add").click()');
    assert.equal(await evaluate('document.getElementById("header-groups-apply").getBoundingClientRect().bottom < innerHeight'), true, 'column group editor actions fit the minimum window');
    await evaluate('document.getElementById("header-groups-cancel").click()');
    await evaluate('document.getElementById("publish").click()');
    await waitFor('window.__requests.at(-1).action === "publishCatalog"');
    publishRequest = await evaluate('window.__requests.at(-1)');
    await deliver({type:'publishResult',action:'publishCatalog',requestId:publishRequest.requestId,success:true,data:existingPublishCatalog});
    await waitFor('!document.getElementById("publish-confirm").disabled');
    assert.equal(await evaluate('document.getElementById("publish-confirm").getBoundingClientRect().bottom < innerHeight'), true, 'Publish actions fit the minimum window');
    const publishScreenshot = await command('Page.captureScreenshot', {format:'png'});
    fs.writeFileSync(path.join(profile, 'publish-dialog.png'), Buffer.from(publishScreenshot.data, 'base64'));
    await evaluate('document.getElementById("publish-cancel").click()');
    await evaluate('document.getElementById("space-groups").click()');
    assert.equal(await evaluate('document.getElementById("space-group-save").getBoundingClientRect().bottom < innerHeight'), true, 'group editor actions fit the minimum window');
    assert.equal(await evaluate('document.getElementById("space-group-members").getBoundingClientRect().height >= 90'), true, 'membership list remains usable at minimum size');
    const groupScreenshot = await command('Page.captureScreenshot', {format:'png'});
    fs.writeFileSync(path.join(profile, 'space-group-editor.png'), Buffer.from(groupScreenshot.data, 'base64'));
    await evaluate('document.getElementById("space-group-cancel").click()');
    snapshot.rows = [];
    snapshot.parameters = [];
    await deliver({ type: 'snapshot', snapshot });
    await waitFor('document.getElementById("counts").textContent.startsWith("0 of 0")');
    assert.equal(await evaluate('document.getElementById("select-revit").disabled'), true);
    assert.equal(await evaluate('document.getElementById("show-revit").disabled'), true);
    assert.deepEqual(errors, [], 'no uncaught browser exceptions');
    console.log(`Browser checks passed: named Space groups, selective Loadwise sync/retry, header colors, saved layouts, multi-sort priorities, whole-band dragging, row grouping, picker/filtering, and 6,000 grouped rows (${largeTableMs}ms).`);
    console.log(`Screenshot: ${screenshotPath}`);
    console.log(`Grouping hierarchy: ${path.join(profile, 'grouping-hierarchy.png')}`);
    console.log(`Column header groups: ${path.join(profile, 'column-header-groups.png')}`);
    console.log(`Parameter picker: ${path.join(profile, 'parameters-picker.png')}`);
  } finally {
    if (command && socket?.readyState === WebSocket.OPEN) {
      try { await command('Browser.close'); } catch { /* Browser can close before its reply. */ }
    }
    socket?.close();
    browser.kill();
  }
}

main().catch(error => { console.error(error); process.exitCode = 1; });
