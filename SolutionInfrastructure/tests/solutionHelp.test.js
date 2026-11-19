'use strict';
module.exports = function ({ test, assert, load, htmlOf }) {
  const fs = require('fs');
  const path = require('path');
  const vm = require('vm');
  const ts = require('typescript');
  const React = require('react');
  const root = path.join(__dirname, '..', 'src', 'webparts', 'solutionInfrastructure');
  function harness(properties = {}) {
    let restored = 0;
    const deferred = [];
    const trigger = { focus: () => { restored++; }, ownerDocument: {
      documentElement: { contains: () => true }, defaultView: { setTimeout: action => deferred.push(action) }
    } };
    const document = { activeElement: trigger };
    const cache = {};
    function helpModule(name) {
      if (cache[name]) { return cache[name]; }
      const filename = path.join(root, name === 'solutionHelpContent' ? name + '.ts' : 'components\\SolutionHelp.tsx');
      const source = ts.transpileModule(fs.readFileSync(filename, 'utf8'), {
        fileName: filename,
        compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5, jsx: ts.JsxEmit.React }
      }).outputText;
      const exports = {};
      vm.runInNewContext(source, {
        exports, document,
        require: dependency => {
          if (dependency === 'react') { return React; }
          if (dependency === '../engine') { return load('engine'); }
          if (dependency === '../solutionHelpContent') { return helpModule('solutionHelpContent'); }
          if (dependency === './ManagerDialog') { return load('components/ManagerDialog'); }
          if (/\.css$/.test(dependency)) { return {}; }
          throw new Error('Unexpected help dependency: ' + dependency);
        }
      }, { filename });
      cache[name] = exports;
      return exports;
    }
    const content = helpModule('solutionHelpContent');
    let closed = 0;
    const component = new (helpModule('SolutionHelp').SolutionHelp)({
      open: true, role: 'manager', onClose: () => { closed++; }, ...properties
    });
    component.setState = (update, callback) => {
      component.state = { ...component.state, ...(typeof update === 'function' ? update(component.state) : update) };
      if (callback) { callback(); }
    };
    function elements(type, element = component.render(), result = []) {
      if (!element || typeof element !== 'object') { return result; }
      if (element.type === type) { result.push(element); }
      React.Children.forEach(element.props && element.props.children, child => elements(type, child, result));
      return result;
    }
    return { component, content, elements, document, trigger, deferred, restored: () => restored, closed: () => closed };
  }
  test('help filters by role and requires explicit capability flags, including in search', () => {
    const h = harness();
    const { enUsSolutionHelp: content, solutionHelpSections: sections } = h.content;
    const manager = sections(content, 'manager');
    const reporter = sections(content, 'reporter');
    assert(manager.some(section => section.id === 'advanced'));
    assert(!reporter.some(section => section.id === 'advanced' || section.id === 'run-recovery'));
    assert(reporter.some(section => section.id === 'submit'));
    assert(!manager.some(section => section.id === 'targets' || section.id === 'shared-documents'));
    assert(sections(content, 'manager', { centralTargets: true }).some(section => section.id === 'targets'));
    assert(!sections(content, 'reporter', { centralTargets: true }).some(section => section.id === 'targets'));
    assert(sections(content, 'reporter', { reporterDocuments: true }).some(section => section.id === 'shared-documents'));
    assert.strictEqual(sections(content, 'manager', {}, ' CENTRAL   REGISTRY ').length, 0);
    assert(sections(content, 'manager', {}, '  RESTORE native  ').some(section => section.id === 'advanced'));
    assert.strictEqual(sections(content, 'reporter', {}, 'unmatchable-help-term').length, 0);
  });
  test('help search announces results, provides an empty state and clears back to accessible navigation', () => {
    const h = harness({ role: 'reporter' });
    const input = h.elements('input')[0];
    assert.strictEqual(input.props.type, 'search');
    input.props.onChange({ currentTarget: { value: 'unmatchable-help-term' } });
    let markup = htmlOf(h.component.render());
    assert(markup.includes(h.content.enUsSolutionHelp.noResults));
    assert(markup.includes('role="status"'));
    assert(markup.includes('aria-live="polite"'));
    assert(!markup.includes('aria-current="true"'));
    let focus = 0;
    h.component.searchInput = { focus: () => { focus++; } };
    h.elements('button').find(button => button.props['aria-label'] === h.content.enUsSolutionHelp.clearSearch).props.onClick();
    assert.strictEqual(focus, 1);
    markup = htmlOf(h.component.render());
    assert(markup.includes('aria-current="true"'));
    assert(!markup.includes('Restore selected version as draft'));
  });
  test('section and recovery navigation focus headings and clear a restrictive search', () => {
    const h = harness();
    let focused = 0;
    h.component.heading = { focus: () => { focused++; } };
    h.elements('button').find(button => button.props['aria-label'] === 'Advanced JSON and Design History: Restore a Definition, Not the Site').props.onClick();
    assert.strictEqual(h.component.state.sectionId, 'advanced');
    assert.strictEqual(focused, 1);
    assert(htmlOf(h.component.render()).includes('Restore does not revert deployed lists'));
    h.component.state.query = 'Restore selected version';
    const buttons = h.elements('button').filter(button => button.props['aria-label'] === 'Save a Draft and Publish a Snapshot');
    assert.strictEqual(buttons.length, 1);
    buttons[0].props.onClick();
    assert.strictEqual(h.component.state.query, '');
    assert.strictEqual(h.component.state.sectionId, 'publish');
    assert.strictEqual(focused, 2);
  });
  test('all button modes retain accessible names and controlled close delegates to ManagerDialog', () => {
    for (const mode of ['text', 'iconText', 'icon']) {
      const h = harness({ buttonDisplayMode: mode });
      for (const button of h.elements('button')) {
        assert.strictEqual(button.props.type, 'button');
        assert.strictEqual(button.props.title, button.props['aria-label']);
        assert(button.props.className.includes('gc-command-button'));
        const markup = htmlOf(button);
        if (mode === 'icon') { assert(markup.includes('gc-visually-hidden')); }
        if (mode !== 'text') { assert(markup.includes('aria-hidden="true"')); }
      }
      const dialogs = h.elements(load('components/ManagerDialog').ManagerDialog);
      assert.strictEqual(dialogs.length, 1);
      dialogs[0].props.onClose();
      assert.strictEqual(h.closed(), 1);
      assert.strictEqual(h.component.props.open, true);
      h.elements('button').find(button => button.props['aria-label'] === h.content.enUsSolutionHelp.close).props.onClick();
      assert.strictEqual(h.closed(), 2);
      h.component.props = { ...h.component.props, open: false };
      assert.strictEqual(h.elements(load('components/ManagerDialog').ManagerDialog).length, 0);
    }
  });
  test('controlled close restores focus and reopening or changing roles clears stale search and selection', () => {
    const h = harness();
    h.component.componentWillMount();
    h.component.state = { query: 'security', sectionId: 'security' };
    const previous = h.component.props;
    h.component.props = { ...previous, open: false };
    h.component.componentDidUpdate(previous);
    assert.strictEqual(h.restored(), 1);
    const next = { ...h.component.props, open: true, role: 'reporter' };
    h.component.componentWillReceiveProps(next);
    h.component.props = next;
    assert.strictEqual(h.component.state.query, '');
    assert.strictEqual(h.component.state.sectionId, '');
    assert(!htmlOf(h.component.render()).includes('Review solution permissions separately'));
    h.component.componentWillUnmount();
    assert.strictEqual(h.restored(), 1);
    assert.strictEqual(h.deferred.length, 1);
    h.deferred[0]();
    assert.strictEqual(h.restored(), 2);
  });
  test('localized content stays text-only and workflow images are labeled as illustrations', () => {
    const h = harness({ role: 'reporter', buttonDisplayMode: 'iconText' });
    const source = h.content.enUsSolutionHelp;
    h.component.props = { ...h.component.props, content: {
      ...source, reporterTitle: 'Aide', search: 'Rechercher',
      sections: [{ ...source.sections.find(section => section.id === 'submit'), title: '<script>not executable</script>' }]
    } };
    const markup = htmlOf(h.component.render());
    assert(markup.includes('Aide'));
    assert(markup.includes('Rechercher'));
    assert(markup.includes('&lt;script&gt;not executable&lt;/script&gt;'));
    assert(!markup.includes('<script>'));
    assert(markup.includes('role="img"'));
    assert(markup.includes('not a screenshot'));
    assert(!markup.includes('href='));
    assert(!h.elements('button').some(button => button.props['aria-label'] === source.documentation));
    let opened = 0;
    h.component.props = { ...h.component.props, onOpenDocumentation: () => { opened++; } };
    h.elements('button').find(button => button.props['aria-label'] === source.documentation).props.onClick();
    assert.strictEqual(opened, 1);
  });
};
