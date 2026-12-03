'use strict';
module.exports = function ({ test, assert, load, solution, managerHarness, htmlOf, uiStrings }) {
  const React = require('react');
  const exportRunReport = load('runReportExport').exportRunReport;
  const Modal = load('components/ManagerDialog').ManagerModal;
  const labels = {
    title: 'Run Report', metadata: 'Run Metadata', operations: 'Operations', fullReport: 'Complete Journal',
    recordType: 'Record Type', key: 'Key', operation: 'Operation', status: 'Status', error: 'Error'
  };
  function report(solutionId) {
    return {
      id: 'run-one', solutionId, releaseId: 'snapshot-one', target: 'https://farm.example/sites/test',
      started: '2026-11-18T12:00:00Z', finished: '2026-11-18T12:01:00Z', status: 'CompletedWithErrors',
      source: 'snapshot', sourceVersion: '4.0', componentVersion: '1.0.0.0', operationKind: 'Infrastructure',
      error: 'One operation failed', warnings: ['Review the result'],
      operations: [{ key: 'one', label: 'Create list', status: 'Failed', error: 'Access denied' }],
      deferredApply: { childRuns: [], needsPublish: false, extraEvidence: { captured: ['complete', 'journal'] } }
    };
  }
  function find(node, predicate) {
    if (!node || typeof node !== 'object') { return undefined; }
    if (predicate(node)) { return node; }
    for (const child of React.Children.toArray(node.props && node.props.children)) {
      const found = find(child, predicate); if (found) { return found; }
    }
  }
  function csvRows(source) {
    const rows = [], row = []; let cell = '', quoted = false;
    for (let index = 1; index < source.length; index++) {
      const character = source[index];
      if (character === '"') {
        if (quoted && source[index + 1] === '"') { cell += '"'; index++; } else { quoted = !quoted; }
      } else if (character === ',' && !quoted) { row.push(cell); cell = ''; }
      else if (character === '\r' && source[index + 1] === '\n' && !quoted) {
        row.push(cell); rows.push(row.splice(0)); cell = ''; index++;
      } else { cell += character; }
    }
    assert.strictEqual(quoted, false); return rows;
  }
  test('run JSON preserves the entire journal and exports use safe filenames and MIME types', () => {
    const value = report('solution-one'); value.id = '../bad:\nname';
    const output = exportRunReport(value, 'json', labels);
    assert.deepStrictEqual(JSON.parse(output.content), value);
    assert.strictEqual(output.type, 'application/json;charset=utf-8');
    assert(/^run-[a-zA-Z0-9_-]+\.json$/.test(output.name));
    assert.strictEqual(exportRunReport(value, 'csv', labels).type, 'text/csv;charset=utf-8');
    assert.strictEqual(exportRunReport(value, 'html', labels).type, 'text/html;charset=utf-8');
  });
  test('HTML run exports escape journal and localized text without executable markup or external resources', () => {
    const value = report('solution-one');
    const hostile = '</pre><script>alert(1)</script><img src="https://outside.example/a" onerror="run()">&\'';
    value.error = hostile; value.operations[0].label = hostile; value.warnings = [hostile];
    value.deferredApply.extraEvidence = { hostile };
    const output = exportRunReport(value, 'html', Object.assign({}, labels, { title: hostile })).content;
    assert(output.startsWith('<!doctype html>')); assert(output.includes('<style>'));
    assert(output.includes('Content-Security-Policy')); assert(output.includes("default-src 'none'"));
    assert(output.includes('&lt;script&gt;')); assert(output.includes('&amp;')); assert(output.includes('&#39;'));
    assert(!/<(?:script|img|iframe|link|svg)\b/i.test(output));
    assert(!output.includes(hostile)); assert(output.includes('extraEvidence'));
    assert(output.includes('<table>')); assert(output.includes('Complete Journal'));
  });
  test('CSV run exports retain multiline quoted cells, metadata, errors, warnings and security operations', () => {
    const value = report('solution-one');
    value.operations[0].label = 'Create "Tasks", then\r\nverify';
    value.solutionSecurity = { result: { operations: [{ path: '/Lists/Tasks', action: 'Grant', status: 'Failed', error: 'No permission' }] } };
    const rows = csvRows(exportRunReport(value, 'csv', labels).content), header = rows[0];
    assert.strictEqual(rows.length, 5);
    const typeIndex = header.indexOf('Record Type'), operationIndex = header.indexOf('Operation');
    assert.strictEqual(rows[1][typeIndex], 'run'); assert.strictEqual(rows[2][typeIndex], 'operation');
    assert.strictEqual(rows[2][operationIndex], value.operations[0].label);
    assert(rows[2].includes(value.started)); assert(rows[2].includes(value.target)); assert(rows[2].includes('Access denied'));
    assert.strictEqual(rows[3][typeIndex], 'warning'); assert(rows[3].includes(value.warnings[0]));
    assert.strictEqual(rows[4][typeIndex], 'security'); assert(rows[4].includes('No permission'));
    assert(rows.every(row => row.length === header.length));
    value.operations = []; value.warnings = []; delete value.solutionSecurity;
    assert.strictEqual(csvRows(exportRunReport(value, 'csv', labels).content).length, 2);
  });
  test('CSV neutralizes spreadsheet formulas even after leading whitespace and control characters', () => {
    for (const hostile of ['=1+1', '+cmd', '-2+3', '@SUM(A1)', ' \t=HYPERLINK("https://outside.example")',
      '\r\n+cmd', '\u0000=1', '\tordinary', '\nordinary']) {
      const value = report(hostile); value.operations[0].label = hostile;
      const rows = csvRows(exportRunReport(value, 'csv', labels).content);
      assert.strictEqual(rows[1][1], "'" + hostile);
      assert.strictEqual(rows[2][rows[0].indexOf('Operation')], "'" + hostile);
    }
  });
  test('View Report routes history to the shared dialog, resets sensitive-content review and defaults to HTML', async () => {
    const definition = solution(), value = report(definition.id);
    const component = managerHarness(definition, { readRun: async () => value });
    component.state.runs = [{ Id: 1, Title: value.id, ReleaseId: value.releaseId, Status: value.status }];
    component.state.exportReviewed = true; component.state.historyReportExportReviewed = true;
    component.state.reportExportFormat = 'csv';
    const button = find(component.renderRuns(), node => node.type === 'button' && node.props.title === uiStrings.RunViewReport);
    await button.props.onClick();
    assert.strictEqual(component.state.historyReport, value);
    assert.strictEqual(component.state.historyReportExportReviewed, false);
    assert.strictEqual(component.state.reportExportFormat, 'html');
    const modal = find(component.renderRunReportDialog(), node => node.type === Modal);
    assert(modal); assert.strictEqual(modal.props.title, uiStrings.RunViewReport);
    assert(!htmlOf(component.renderRuns()).includes('Access denied'));
    const download = () => find(component.renderRunReportDialog(), node => node.type === 'button' && node.props.title === uiStrings.DownloadReport);
    assert.strictEqual(download().props.disabled, true);
    const checkbox = find(modal, node => node.type === 'input' && node.props.type === 'checkbox');
    const reportMarkup = htmlOf(React.createElement('div', undefined, modal.props.children));
    assert(reportMarkup.includes(uiStrings.RunReportExportReview));
    assert(!reportMarkup.includes(uiStrings.ExportReview));
    checkbox.props.onChange({ currentTarget: { checked: true }, target: { checked: true } });
    assert.strictEqual(download().props.disabled, false);
    const selector = find(component.renderRunReportDialog(), node => node.type === 'select' && node.props['aria-label'] === uiStrings.RunReportFormat);
    assert.strictEqual(selector.props.value, 'html');
    selector.props.onChange({ currentTarget: { value: 'json' } });
    assert.strictEqual(component.state.reportExportFormat, 'json');
    let downloaded;
    component.downloadRunReport = (selected, reviewed) => {
      assert.strictEqual(reviewed, true);
      downloaded = exportRunReport(selected, component.state.reportExportFormat, labels);
    };
    await download().props.onClick();
    assert.strictEqual(downloaded.type, 'application/json;charset=utf-8');
    assert.deepStrictEqual(JSON.parse(downloaded.content), value);
    modal.props.onClose(); assert.strictEqual(component.state.historyReport, undefined);
    assert.strictEqual(component.state.historyReportExportReviewed, false);
    assert(!find(component.renderRuns(), node => node.type === Modal));
  });
  test('report downloads enforce review and history rejects a mismatched journal without hiding inline progress', async () => {
    const definition = solution(), value = report('another-solution');
    const component = managerHarness(definition, { readRun: async () => value });
    assert.throws(() => component.downloadRunReport(value, false), /./);
    await component.openRunReport(value.id);
    assert.strictEqual(component.state.historyReport, undefined);
    assert.strictEqual(component.state.error, uiStrings.RunReportIdentity);
    value.solutionId = definition.id;
    const html = htmlOf(component.renderReport(value));
    assert(html.includes('Access denied')); assert(html.includes(uiStrings.RunReportFormat));
    assert(!find(component.renderReport(value), node => node.type === Modal));
    for (const mode of ['text', 'iconText', 'icon']) {
      component.props.buttonDisplayMode = mode;
      const button = find(component.renderReport(value), node => node.type === 'button' && node.props.title === uiStrings.DownloadReport);
      assert.strictEqual(button.props['aria-label'], uiStrings.DownloadReport);
      if (mode === 'icon') { assert(htmlOf(button).includes('gc-visually-hidden')); }
    }
  });
  test('a Run History report fetched for a previously selected solution does not open in the new solution', async () => {
    const definition = solution(), value = report(definition.id); let finish;
    const component = managerHarness(definition, { readRun: () => new Promise(resolve => { finish = resolve; }) });
    const pending = component.openRunReport(value.id);
    component.state.design = Object.assign({}, definition, { id: 'different-solution' });
    finish(value); await pending;
    assert.strictEqual(component.state.historyReport, undefined);
    assert.strictEqual(component.state.error, uiStrings.RunReportIdentity);
  });
  test('a run report opens only after perform and busy focus teardown have completed', async () => {
    const definition = solution(), value = report(definition.id);
    const component = managerHarness(definition, { readRun: async () => value });
    const perform = component.perform.bind(component), setState = component.setState.bind(component);
    let finished = false, focusReleased = false;
    component.perform = async action => {
      await perform(async () => {
        await action();
        assert.strictEqual(component.state.historyReport, undefined);
      });
      finished = true;
    };
    component.removeBusyOverlay = () => { focusReleased = true; };
    component.setState = update => {
      if (update && update.historyReport) {
        assert.strictEqual(finished, true);
        assert.strictEqual(focusReleased, true);
        assert.strictEqual(component.state.busy, false);
      }
      setState(update);
    };
    await component.openRunReport(value.id);
    assert.strictEqual(component.state.historyReport, value);
  });
  test('run report opening discards context changes and cancellation during busy teardown', async () => {
    for (const change of ['solution', 'tab', 'close', 'unmount']) {
      const definition = solution(), value = report(definition.id);
      const component = managerHarness(definition, { readRun: async () => value });
      const perform = component.perform.bind(component);
      component.perform = async action => {
        await perform(action);
        if (change === 'solution') { component.state.design = Object.assign({}, definition, { id: 'new-solution' }); }
        if (change === 'tab') { component.state.tab = 'resources'; }
        if (change === 'close') { component.closeRunReport(); }
        if (change === 'unmount') { component.mounted = false; }
      };
      await component.openRunReport(value.id);
      assert.strictEqual(component.state.historyReport, undefined);
    }
  });
  test('rapid report clicks do not open a second dialog or replace an in-flight selection', async () => {
    const definition = solution(), value = report(definition.id); let finish; let reads = 0;
    const component = managerHarness(definition, { readRun: () => {
      reads++; return new Promise(resolve => { finish = resolve; });
    } });
    const pending = component.openRunReport(value.id);
    await component.openRunReport('another-run');
    assert.strictEqual(reads, 1); assert.strictEqual(component.state.historyReport, undefined);
    finish(value); await pending;
    assert.strictEqual(component.state.historyReport, value);
  });
  test('an open run report disables and hides the Manager background and guards context until closed', async () => {
    const definition = solution(), value = report(definition.id), states = [];
    const component = managerHarness(definition, { readRun: async () => value }, state => states.push(state));
    component.state.tab = 'runs';
    component.dirty = () => false;
    const background = () => find(component.render(), node => node.type === 'fieldset' && node.props.className === 'sim-resource-background');
    assert.strictEqual(background().props.disabled, false);
    await component.openRunReport(value.id);
    assert.strictEqual(background().props.disabled, true);
    assert.strictEqual(background().props['aria-hidden'], true);
    assert.strictEqual(states[states.length - 1].dirty, true);
    let prevented = false;
    const unload = { preventDefault: () => { prevented = true; }, returnValue: undefined };
    component.unload(unload);
    assert.strictEqual(prevented, true); assert(unload.returnValue);
    find(component.renderRunReportDialog(), node => node.type === Modal).props.onClose();
    assert.strictEqual(background().props.disabled, false);
    assert.strictEqual(background().props['aria-hidden'], undefined);
    assert.strictEqual(states[states.length - 1].dirty, false);
    prevented = false; component.unload({ preventDefault: () => { prevented = true; } });
    assert.strictEqual(prevented, false);
    await component.openRunReport(value.id);
    component.state.historyReportExportReviewed = true;
    component.state.design = Object.assign({}, definition, { id: 'another-solution' });
    component.componentDidUpdate();
    assert.strictEqual(component.state.historyReport, undefined);
    assert.strictEqual(component.state.historyReportExportReviewed, false);
    assert.strictEqual(background().props.disabled, false);
  });
};
