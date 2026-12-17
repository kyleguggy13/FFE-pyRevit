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
  near(rectangular.capacity, 1512.9042166755844);

  const round = app.buildCheck(stateWith(roundDuct())).selected;
  near(round.result.velocity, 1870.882596345545);
  near(round.result.pressureDrop, 0.3405892216469363);
  near(round.capacity, 927.3153508413018);
});

test('friction and velocity keep separate targets and limits', () => {
  const state = stateWith(rectangularDuct());
  assert.equal(app.buildGrid(state).status, 'ready');
  state.settings.metric = 'velocity';
  const grid = app.buildGrid(state);
  assert.equal(grid.status, 'ready');
  assert.ok(grid.cells.every(cell => cell.velocity >= 400 && cell.velocity <= 2000));
  near(app.buildCheck(state).selected.capacity, 2000);
});

test('capacity at target needs no airflow', () => {
  const state = app.createState(null);
  Object.assign(state.size, { width: '20', height: '12' });
  const check = app.buildCheck(state);
  assert.equal(check.selected.result, null);
  near(check.selected.capacity, 1512.9042166755844);
  state.settings.criteria.pressure_drop.target = '';
  assert.equal(app.buildCheck(state).selected.capacity, null);
});

test('saved settings restore usable values and ignore the rest', () => {
  const restored = app.mergeSettings({
    metric: 'velocity', maxSize: '60', maxAspect: '0.5',
    criteria: { velocity: { target: '900', min: '', max: '-5' } }
  });
  assert.equal(restored.metric, 'velocity');
  assert.equal(restored.maxSize, '60');
  assert.equal(restored.maxAspect, '4');
  assert.deepEqual(restored.criteria.velocity, { target: '900', min: '400', max: '2000' });
  assert.equal(restored.criteria.pressure_drop.target, '0.08');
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
  state.settings.criteria.pressure_drop.min = '0.5';
  assert.match(app.buildGrid(state).message, /minimum friction is higher/);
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
    state.settings.criteria.pressure_drop.target = '0.1';
    state.pendingAction = name === 'cancel' ? 'select' : 'apply';
    app.applyBridgeResult(state, result);
    assert.equal(state.pendingAction, null);
    assert.equal(state.airflow, '2400');
    assert.equal(state.size.width, '20');
    assert.equal(state.settings.criteria.pressure_drop.target, '0.1');
    assert.equal(state.status.message, result.message);
    assert.equal(state.duct.widthIn, name === 'apply' ? 20 : 24);
  }
});

test('selecting another duct reloads size and airflow but not the target', () => {
  const state = stateWith(rectangularDuct());
  state.settings.criteria.pressure_drop.target = '0.1';
  state.pendingAction = 'select';
  app.applyBridgeResult(state, { status: 'ready', message: 'Loaded', duct: { ...roundDuct(), flowCfm: 0 } });
  assert.equal(state.shape, 'round');
  assert.equal(state.size.diameter, '14');
  assert.equal(state.airflow, '');
  assert.equal(state.settings.criteria.pressure_drop.target, '0.1');
  assert.match(state.status.message, /no airflow/);
});

test('CSV exports both table shapes', () => {
  const state = stateWith(roundDuct());
  state.settings.criteria.pressure_drop.max = '1';
  assert.match(app.buildCsv(app.buildGrid(state), 'pressure_drop'), /\n14,1\.0690,1870\.9,0\.3406,/);
  const rectangular = app.buildCsv(app.buildGrid(stateWith(rectangularDuct())), 'pressure_drop');
  assert.match(rectangular, /^Height \(in\),W=/);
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
