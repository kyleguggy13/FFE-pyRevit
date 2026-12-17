// Run: node --test tests/ductulator.test.cjs
// Exercise the production calculation, state, and Revit bridge functions without a browser.
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const { test } = require('node:test');

const support = path.join(__dirname,
  '../FFE-pyRevit.extension/FFE-pyRevit.tab/MEPTools.panel/Ductulator.pushbutton/support');
const app = require(path.join(support, 'app.js'));

const rectangularDuct = () => ({
  elementId: 101, shape: 'rectangular', widthIn: 24, heightIn: 12, flowCfm: 2000,
  systemName: 'Supply 1', writeState: { width: 'writable', height: 'writable' }
});
const roundDuct = () => ({
  elementId: 202, shape: 'round', diameterIn: 14, flowCfm: 2000,
  writeState: { diameter: 'writable' }
});

const ductTypes = [
  { id: 11, shape: 'rectangular', name: 'Rectangular Duct: Taps' },
  { id: 21, shape: 'round', name: 'Round Duct: Taps' },
  { id: 22, shape: 'round', name: 'Round Duct: Tees' }
];

function stateWith(duct) {
  const state = app.createState(null);
  app.loadDuctIntoState(state, duct);
  return state;
}

function near(actual, expected) {
  assert.ok(Math.abs(actual - expected) / expected < 1e-9, `${actual} is not ${expected}`);
}

// Expected values come from the two-tab version (v1.0).
test('calculations match v1.0', () => {
  const state = stateWith(rectangularDuct());
  state.size.width = '20';
  const rectangular = app.buildCheck(state).selected;
  near(rectangular.result.velocity, 1200);
  near(rectangular.result.pressureDrop, 0.13497920453100407);
  near(rectangular.capacity.airflow, 1512.9042166755844);

  const round = app.buildCheck(stateWith(roundDuct())).selected;
  near(round.result.velocity, 1870.882596345545);
  near(round.result.pressureDrop, 0.3405892216469363);
  near(round.capacity.airflow, 927.3153508413018);
});

test('services carry the VA Table 3-3 limits', () => {
  const limits = Object.entries(app.SERVICES).map(([key, value]) => [key, value.velocity, value.friction]);
  assert.deepEqual(limits, [['low', 1500, 0.08], ['medium', 2500, 0.2], ['transfer', 750, 0.04]]);
});

test('the table passes only sizes that meet both limits', () => {
  for (const [service, airflow] of [['low', 2000], ['low', 40000], ['medium', 12000], ['transfer', 900]]) {
    for (const shape of ['round', 'rectangular']) {
      const state = app.createState(null);
      Object.assign(state, { service, shape, airflow: String(airflow) });
      const { velocity, friction } = app.SERVICES[service];
      const grid = app.buildGrid(state);
      const options = grid.rows || grid.cells;
      for (const option of options) {
        const passes = option.velocity <= velocity && option.pressureDrop <= friction;
        assert.equal(option.isOver, !passes);
      }
      assert.equal(grid.passingCount, options.filter(option => !option.isOver).length);
      assert.ok(grid.passingCount > 0);
    }
  }
});

test('either limit can govern', () => {
  const state = app.createState(null);
  Object.assign(state, { airflow: '2000', size: { diameter: '', width: '20', height: '12' } });
  let checked = app.buildCheck(state).selected;
  assert.equal(checked.use.governs, 'friction');
  assert.equal(checked.capacity.governs, 'friction');

  Object.assign(state, { airflow: '30000', size: { diameter: '', width: '60', height: '40' } });
  checked = app.buildCheck(state).selected;
  assert.equal(checked.use.governs, 'velocity');
  assert.equal(checked.capacity.governs, 'velocity');
  near(checked.capacity.airflow, 1500 * 60 * 40 / 144);
});

test('a size exactly at the limit passes', () => {
  const state = app.createState(null);
  Object.assign(state, { airflow: '3000', size: { diameter: '', width: '24', height: '12' } });
  state.limits.low.friction = '1';
  const check = app.buildCheck(state);
  assert.equal(check.selected.result.velocity, 1500);
  assert.deepEqual(check.warnings, []);
  assert.equal(app.buildGrid(state).cells.find(c => c.widthIn === 24 && c.heightIn === 12).isOver, false);
});

test('an over-limit size warns but can still be applied', () => {
  const state = stateWith(rectangularDuct());
  state.airflow = '3000';
  state.size.width = '20';
  const text = app.buildCheck(state).warnings.join(' ');
  assert.match(text, /Velocity 1,800 fpm is over the 1,500 fpm limit\./);
  assert.match(text, /Friction 0\.\d+ is over the 0\.08 limit\. Review deviations with the VA\./);
  assert.equal(app.getApplyState(state).enabled, true);
});

test('capacity needs no airflow, but does need both limits', () => {
  const state = app.createState(null);
  Object.assign(state.size, { width: '20', height: '12' });
  assert.equal(app.buildCheck(state).selected.result, null);
  near(app.buildCheck(state).selected.capacity.airflow, 1512.9042166755844);
  state.limits.low.velocity = '';
  assert.equal(app.buildCheck(state).selected.capacity, null);
});

test('very low airflow still shows the smallest passing size', () => {
  const state = app.createState(null);
  Object.assign(state, { shape: 'round', airflow: '10' });
  assert.deepEqual(app.buildGrid(state).rows.map(row => row.diameterIn), [4]);
});

test('altered limits stay with their service and are never saved', () => {
  const state = stateWith({ ...rectangularDuct(), service: 'medium' });
  assert.equal(state.service, 'medium');
  state.limits.medium.velocity = '3000';
  assert.equal(app.areLimitsChanged(state), true);
  app.loadDuctIntoState(state, { ...rectangularDuct(), service: 'low' });
  assert.equal(state.service, 'low');
  assert.equal(app.areLimitsChanged(state), false);
  state.service = 'medium';
  assert.equal(state.limits.medium.velocity, '3000');
  assert.equal(JSON.stringify(app.mergeSettings(state.settings)).includes('3000'), false);
});

test('a duct with no usable suggestion starts as low pressure', () => {
  for (const service of [null, undefined, 'toString']) {
    assert.equal(stateWith({ ...rectangularDuct(), service }).service, 'low');
  }
});

test('saved settings restore usable values and ignore old targets', () => {
  assert.deepEqual(app.mergeSettings({
    metric: 'velocity', maxSize: '60', maxAspect: '0.5',
    criteria: { velocity: { target: '900', min: '400', max: '2000' } }
  }), { metric: 'velocity', maxSize: '60', maxAspect: '4' });
  for (const bad of [null, 'text', { metric: 'toString' }]) {
    assert.deepEqual(app.mergeSettings(bad), app.mergeSettings(null));
  }
});

test('table explains missing, invalid, and unmatched inputs', () => {
  const state = app.createState(null);
  assert.match(app.buildGrid(state).message, /Enter an airflow/);
  state.airflow = '-5';
  assert.match(app.buildGrid(state).message, /greater than zero/);
  state.airflow = '2000';
  state.settings.maxSize = '6';
  assert.equal(app.buildGrid(state).status, 'empty');
  state.settings.maxSize = '120';
  state.limits.low.friction = '';
  assert.match(app.buildGrid(state).message, /maximum friction/);
});

test('apply explains why it is unavailable', () => {
  const reason = state => {
    const apply = app.getApplyState(state);
    assert.equal(apply.enabled, false);
    assert.equal(apply.payload, null);
    return apply.reason;
  };
  assert.match(reason(app.createState(null)), /Select a Revit duct/);

  const state = stateWith(rectangularDuct());
  assert.match(reason(state), /current size/);
  state.size.width = '';
  assert.match(reason(state), /Choose a size/);
  state.size.width = '20';
  state.pendingAction = 'apply';
  assert.match(reason(state), /Waiting for Revit/);
  state.pendingAction = null;
  state.duct.writeState.height = 'readonly';
  assert.match(reason(state), /height/);
  state.shape = 'round';
  assert.match(reason(state), /no round duct types/);
  state.duct.ductTypes = ductTypes;
  assert.match(reason(state), /Choose a size/);
  state.size.diameter = '16';
  assert.match(reason(state), /Choose a round duct type/);
});

test('apply sends the payload script.py expects', () => {
  const rectangular = stateWith(rectangularDuct());
  rectangular.size.width = '20';
  assert.deepEqual(app.getApplyState(rectangular).payload,
    { elementId: 101, shape: 'rectangular', widthIn: 20, heightIn: 12 });

  const round = stateWith(roundDuct());
  round.size.diameter = '15.5';
  assert.deepEqual(app.getApplyState(round).payload,
    { elementId: 202, shape: 'round', diameterIn: 15.5 });
});

test('a shape change sends the chosen duct type, or the only one', () => {
  const toRound = stateWith({ ...rectangularDuct(), ductTypes });
  toRound.shape = 'round';
  toRound.size.diameter = '16';
  toRound.ductTypeIds.round = '22';
  assert.deepEqual(app.getApplyState(toRound).payload,
    { elementId: 101, ductTypeId: 22, shape: 'round', diameterIn: 16 });

  // A read-only size on the old shape does not matter once the type changes.
  toRound.duct.writeState.width = 'readonly';
  assert.equal(app.getApplyState(toRound).enabled, true);

  const toRectangular = stateWith({ ...roundDuct(), ductTypes });
  toRectangular.shape = 'rectangular';
  Object.assign(toRectangular.size, { width: '20', height: '12' });
  assert.deepEqual(app.getApplyState(toRectangular).payload,
    { elementId: 202, ductTypeId: 11, shape: 'rectangular', widthIn: 20, heightIn: 12 });

  toRectangular.shape = 'round';
  assert.equal(app.getApplyState(toRectangular).payload, null);
});

test('apply, cancel, and failure keep what the user typed', () => {
  const results = {
    apply: { status: 'ready', message: 'Updated', duct: { ...rectangularDuct(), widthIn: 20 } },
    cancel: { status: 'warning', message: 'Duct selection canceled.' },
    failure: { status: 'error', message: 'Revit refused.' }
  };
  for (const [name, result] of Object.entries(results)) {
    const state = stateWith(rectangularDuct());
    state.airflow = '2400';
    state.size.width = '20';
    state.limits.low.friction = '0.1';
    state.service = 'transfer';
    state.pendingAction = name === 'cancel' ? 'select' : 'apply';
    app.applyBridgeResult(state, result);
    assert.equal(state.pendingAction, null);
    assert.equal(state.airflow, '2400');
    assert.equal(state.size.width, '20');
    assert.equal(state.limits.low.friction, '0.1');
    assert.equal(state.service, 'transfer');
    assert.equal(state.status.message, result.message);
    assert.equal(state.duct.widthIn, name === 'apply' ? 20 : 24);
  }
});

test('selecting another duct reloads size and airflow but not altered limits', () => {
  const state = stateWith(rectangularDuct());
  state.limits.low.friction = '0.1';
  state.pendingAction = 'select';
  app.applyBridgeResult(state, { status: 'ready', message: 'Loaded', duct: { ...roundDuct(), flowCfm: 0 } });
  assert.equal(state.shape, 'round');
  assert.equal(state.size.diameter, '14');
  assert.equal(state.airflow, '');
  assert.equal(state.limits.low.friction, '0.1');
  assert.match(state.status.message, /no airflow/);
});

test('CSV exports only sizes within both limits', () => {
  const state = stateWith(roundDuct());
  const round = app.buildCsv(app.buildGrid(state), 'pressure_drop').split('\n');
  assert.ok(app.buildGrid(state).rows.some(row => row.isOver));
  assert.equal(round.length - 1, app.buildGrid(state).passingCount);
  assert.ok(round.slice(1).every(line => Number(line.split(',')[3]) <= 0.08));

  const grid = app.buildGrid(stateWith(rectangularDuct()));
  const values = app.buildCsv(grid, 'pressure_drop').split('\n').slice(1)
    .flatMap(line => line.split(',').slice(1)).filter(Boolean).map(Number);
  assert.equal(values.length, grid.passingCount);
  assert.ok(values.every(value => value <= 0.08));
});

test('page has every element the script looks up, and no missing files', () => {
  const html = fs.readFileSync(path.join(support, 'index.html'), 'utf8');
  const source = fs.readFileSync(path.join(support, 'app.js'), 'utf8');
  const ids = new Set(Array.from(html.matchAll(/ id="([^"]+)"/g), match => match[1]));
  for (const match of source.matchAll(/byId\("([^"]+)"\)/g)) assert.ok(ids.has(match[1]), match[1]);
  for (const match of html.matchAll(/(?:src|href)="([^"]+)"/g)) {
    assert.ok(fs.existsSync(path.join(support, match[1])), match[1]);
  }
});
