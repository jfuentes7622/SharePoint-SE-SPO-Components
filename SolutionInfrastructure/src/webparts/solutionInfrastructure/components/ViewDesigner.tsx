import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { dialogCloseButton } from './ManagerDialog';
import { ResourceDefinition, ViewDefinition, clone, newId, validateViewDefinition, validateViewCaml } from '../engine';
import { ViewColumn, ViewFilter, ViewOrder, ViewQueryDesign, viewColumns, blankViewFilter, blankViewQuery,
  readViewQuery, writeViewQuery, viewFilterOperators, viewQueryIssue } from '../viewDesigner';

export type ViewTab = 'columns' | 'filters' | 'sorting' | 'grouping' | 'settings' | 'advanced';
export interface IViewDesignerProps {
  resource: ResourceDefinition; view: ViewDefinition; disabled: boolean;
  onSave: (view: ViewDefinition) => void; onCancel: () => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export interface IViewDesignerState {
  view: ViewDefinition; config: ViewQueryDesign; tab: ViewTab; search: string; error: string;
  visual: boolean; queryChanged: boolean; replaceConfirmed: boolean;
}

export class ViewDesigner extends React.Component<IViewDesignerProps, IViewDesignerState> {
  private readonly id: string = 'sim-view-' + newId();
  private dialog: HTMLDivElement;
  private previousFocus: HTMLElement;
  private tabButtons: { [key: string]: HTMLButtonElement } = {};
  public constructor(props: IViewDesignerProps) {
    super(props);
    const parsed = readViewQuery(props.view.query, viewColumns(props.resource));
    this.state = { view: clone(props.view), config: parsed.design || blankViewQuery(), visual: parsed.supported,
      queryChanged: false, tab: 'columns', search: '', error: '', replaceConfirmed: false };
  }
  public componentDidMount(): void {
    this.previousFocus = document.activeElement as HTMLElement;
    this.dialog.focus();
  }
  public componentWillUnmount(): void {
    if (this.previousFocus && document.documentElement.contains(this.previousFocus)) { this.previousFocus.focus(); }
  }
  private query(): string {
    return this.state.visual && this.state.queryChanged ? writeViewQuery(this.state.config, viewColumns(this.props.resource)) : this.state.view.query;
  }
  private button(label: string, icon: string, action: () => void, disabled: boolean = false): JSX.Element {
    return this.props.renderButton(label, icon, action, disabled || this.props.disabled);
  }
  private update(mutator: (config: ViewQueryDesign) => void): void {
    const config = clone(this.state.config); mutator(config);
    this.setState({ config, queryChanged: true, error: '' });
  }
  private save(): void {
    try {
      if (this.props.disabled) { throw new Error(strings.ViewEditorLocked); }
      if (this.state.visual && this.state.queryChanged) {
        const issue = viewQueryIssue(this.state.config, viewColumns(this.props.resource));
        if (issue) { throw new Error(strings[issue]); }
      }
      const view = clone(this.state.view); view.query = this.query();
      validateViewDefinition(view, this.props.resource); validateViewCaml(view);
      this.props.onSave(view);
    } catch (error) {
      console.error('[ViewDesigner] ' + error.message);
      this.setState({ error: error.message });
    }
  }
  private fieldLabel(column: ViewColumn): string {
    const duplicate = viewColumns(this.props.resource).filter(value => value.title === column.title).length > 1;
    return column.title + (duplicate ? ' (' + column.name + ')' : '');
  }
  private select(label: string, value: string, options: { key: string; text: string }[], change: (value: string) => void): JSX.Element {
    return <label className="sim-input">{label}<select value={value} onChange={event => change(event.currentTarget.value)}>
      {options.map(option => <option key={option.key} value={option.key} aria-selected={value === option.key}>{option.text}</option>)}
    </select></label>;
  }
  private text(label: string, value: string, change: (value: string) => void, type: string = 'text'): JSX.Element {
    const props = { value, onChange: (event: React.ChangeEvent<HTMLInputElement>) => change(event.currentTarget.value) };
    const input = type === 'search' ? <input type="search" {...props} /> : type === 'number' ? <input type="number" step="any"
      aria-valuemin={label === strings.ViewItemsPerPage ? 1 : undefined} aria-valuemax={label === strings.ViewItemsPerPage ? 500 : undefined}
      aria-valuenow={value.trim() && isFinite(Number(value)) ? Number(value) : undefined} {...props} /> :
      type === 'date' ? <input type="date" {...props} /> : <input type="text" {...props} />;
    return <label className="sim-input">{label}{input}</label>;
  }
  private tabs(): { key: ViewTab; label: string; icon: string }[] {
    return [{ key: 'columns', label: strings.Columns, icon: 'Column' }, { key: 'filters', label: strings.ViewFilters, icon: 'Filter' },
      { key: 'sorting', label: strings.ViewSorting, icon: 'Sort' }, { key: 'grouping', label: strings.ViewGrouping, icon: 'GroupedList' },
      { key: 'settings', label: strings.ViewSettings, icon: 'Settings' }, { key: 'advanced', label: strings.Advanced, icon: 'Code' }];
  }
  private moveColumn(index: number, direction: number): void {
    const view = clone(this.state.view); const target = index + direction;
    const name = view.fields[index]; view.fields[index] = view.fields[target]; view.fields[target] = name;
    this.setState({ view, error: '' });
  }
  private renderColumns(): JSX.Element {
    const columns = viewColumns(this.props.resource);
    const selected = this.state.view.fields;
    return <div className="sim-view-columns">
      <div>
        {this.text(strings.ViewSearchColumns, this.state.search, search => this.setState({ search }), 'search')}
        <p className="sim-note">{strings.ViewColumnHelp}</p>
        <ul className="sim-view-picker">{columns.filter(column => (column.title + ' ' + column.name).toLowerCase().indexOf(this.state.search.toLowerCase()) >= 0)
          .map(column => <li key={column.name}><label className="sim-check">
            <input type="checkbox" checked={selected.indexOf(column.name) >= 0} aria-checked={selected.indexOf(column.name) >= 0} onChange={event => {
              const view = clone(this.state.view);
              view.fields = event.currentTarget.checked ? view.fields.concat([column.name]) : view.fields.filter(name => name !== column.name);
              this.setState({ view, error: '' });
            }} />{this.fieldLabel(column)}
          </label></li>)}</ul>
      </div>
      <div><h3>{strings.ViewSelectedColumns} ({selected.length})</h3>
        <ol className="sim-view-picker">{selected.map((name, index) => {
          const column = columns.filter(value => value.name === name)[0];
          const label = column ? this.fieldLabel(column) : name;
          return <li key={name} className="sim-view-selected">
            <span>{label}{!column && <strong className="sim-warning"> {strings.ViewMissingColumn}</strong>}</span>
            <div className="sim-toolbar">
              {this.button(strings.ViewMoveUp + ': ' + label, 'Up', () => this.moveColumn(index, -1), index === 0)}
              {this.button(strings.ViewMoveDown + ': ' + label, 'Down', () => this.moveColumn(index, 1), index === selected.length - 1)}
              {this.button(strings.ViewRemoveColumn + ': ' + label, 'Cancel', () => {
                const view = clone(this.state.view); view.fields = view.fields.filter(value => value !== name); this.setState({ view, error: '' });
              })}
            </div>
          </li>;
        })}</ol>
      </div>
    </div>;
  }
  private renderQueryGuard(): JSX.Element {
    return <div><p className="sim-warning" role="status">{strings.ViewAdvancedPreserved}</p>
      {this.button(strings.ViewLoadVisual, 'Refresh', () => {
        const query = this.query();
        const parsed = readViewQuery(query, viewColumns(this.props.resource));
        if (!parsed.supported) { this.setState({ error: strings.ViewCannotLoadVisual }); return; }
        const view = clone(this.state.view); view.query = query;
        this.setState({ view, config: parsed.design, visual: true, queryChanged: false, error: '' });
      })}
      <label className="sim-check"><input type="checkbox" checked={this.state.replaceConfirmed} aria-checked={this.state.replaceConfirmed}
        onChange={event => this.setState({ replaceConfirmed: event.currentTarget.checked })} />{strings.ViewReplaceAcknowledge}</label>
      {this.button(strings.ViewReplaceQuery, 'Refresh', () => this.setState({
        config: blankViewQuery(), visual: true, queryChanged: true, replaceConfirmed: false, error: ''
      }), !this.state.replaceConfirmed)}
    </div>;
  }
  private changeFilter(index: number, mutator: (filter: ViewFilter) => void): void {
    this.update(config => mutator(config.filters[index]));
  }
  private renderFilterValue(filter: ViewFilter, index: number, column: ViewColumn): JSX.Element {
    if (filter.operator === 'IsNull' || filter.operator === 'IsNotNull') { return <span />; }
    const change = (value: string): void => this.changeFilter(index, next => next.value = value);
    if (column.type === 'Boolean') {
      return this.select(strings.ViewValue, filter.value, [{ key: '1', text: strings.ViewYes }, { key: '0', text: strings.ViewNo }], change);
    }
    if (column.type === 'Choice') {
      return this.select(strings.ViewValue, filter.value, [{ key: '', text: strings.ViewChooseValue }]
        .concat(column.choices.map(value => ({ key: value, text: value }))), change);
    }
    if (column.type === 'DateTime' || column.type === 'User') {
      const date = column.type === 'DateTime';
      return <div className="sim-view-value">
        {this.select(strings.ViewValueSource, filter.source, [{ key: 'literal', text: date ? strings.ViewSpecificDate : strings.ViewSpecificUser },
          { key: date ? 'today' : 'me', text: date ? strings.ViewToday : strings.ViewMe }], source =>
          this.changeFilter(index, next => { next.source = source === 'literal' ? 'literal' : date ? 'today' : 'me'; next.value = source === 'today' ? '0' : ''; }))}
        {filter.source !== 'me' && this.text(filter.source === 'today' ? strings.ViewDayOffset : date ? strings.ViewValue : strings.ViewUserId,
          filter.value, change, filter.source === 'today' || !date ? 'number' : 'date')}
      </div>;
    }
    return this.text(column.type === 'Lookup' ? strings.ViewLookupId : strings.ViewValue, filter.value, change,
      ['Number', 'Currency', 'Lookup'].indexOf(column.type) >= 0 ? 'number' : 'text');
  }
  private renderFilters(): JSX.Element {
    const columns = viewColumns(this.props.resource).filter(column => column.filter);
    return <div><p className="sim-note">{strings.ViewFilterHelp}</p>
      {this.select(strings.ViewMatch, this.state.config.join, [{ key: 'And', text: strings.ViewMatchAll }, { key: 'Or', text: strings.ViewMatchAny }],
        value => this.update(config => config.join = value === 'Or' ? 'Or' : 'And'))}
      {this.state.config.filters.map((filter, index) => {
        const column = columns.filter(value => value.name === filter.field)[0];
        return <fieldset key={index} className="sim-view-rule"><legend>{strings.ViewCondition} {index + 1}</legend>
          <div className="sim-view-rule-grid">
            {this.select(strings.ViewColumn, filter.field, columns.map(value => ({ key: value.name, text: this.fieldLabel(value) })), value =>
              this.update(config => config.filters[index] = blankViewFilter(columns.filter(item => item.name === value)[0])))}
            {this.select(strings.ViewOperator, filter.operator, viewFilterOperators(column).map(value => ({ key: value, text: strings['ViewOp' + value] })),
              value => this.changeFilter(index, next => next.operator = value))}
            {this.renderFilterValue(filter, index, column)}
          </div>
          {this.button(strings.ViewRemoveCondition + ' ' + (index + 1), 'Cancel', () => this.update(config => config.filters.splice(index, 1)))}
        </fieldset>;
      })}
      {this.button(strings.ViewAddCondition, 'Add', () => this.update(config => config.filters.push(blankViewFilter(columns[0]))), !columns.length)}
      <p className="sim-note">{strings.ViewIdentityHelp}</p>
    </div>;
  }
  private renderOrders(grouping: boolean): JSX.Element {
    const columns = viewColumns(this.props.resource).filter(column => grouping ? column.group : column.sort);
    const orders = grouping ? this.state.config.groups : this.state.config.sorts;
    const update = (mutator: (values: ViewOrder[]) => void): void => this.update(config => mutator(grouping ? config.groups : config.sorts));
    return <div><p className="sim-note">{grouping ? strings.ViewGroupHelp : strings.ViewSortHelp}</p>
      {orders.map((order, index) => <fieldset key={index} className="sim-view-rule">
        <legend>{index === 0 ? strings.ViewFirstColumn : strings.ViewSecondColumn}</legend>
        <div className="sim-view-rule-grid">
          {this.select(strings.ViewColumn, order.field, columns.filter(column => column.name === order.field ||
            !orders.some(other => other.field === column.name)).map(column => ({ key: column.name, text: this.fieldLabel(column) })),
            value => update(values => values[index].field = value))}
          {this.select(strings.ViewDirection, order.ascending ? 'asc' : 'desc',
            [{ key: 'asc', text: strings.ViewAscending }, { key: 'desc', text: strings.ViewDescending }],
            value => update(values => values[index].ascending = value === 'asc'))}
        </div>
        {this.button(strings.ViewRemoveOrder + ' ' + (index + 1), 'Cancel', () => update(values => values.splice(index, 1)))}
      </fieldset>)}
      {this.button(grouping ? strings.ViewAddGroup : strings.ViewAddSort, 'Add', () => {
        const column = columns.filter(value => !orders.some(order => order.field === value.name))[0];
        update(values => values.push({ field: column.name, ascending: true }));
      }, orders.length >= 2 || !columns.some(column => !orders.some(order => order.field === column.name)))}
      {grouping && this.select(strings.ViewGroupDisplay, this.state.config.collapse ? 'collapsed' : 'expanded',
        [{ key: 'expanded', text: strings.ViewExpanded }, { key: 'collapsed', text: strings.ViewCollapsed }],
        value => this.update(config => config.collapse = value === 'collapsed'))}
    </div>;
  }
  private renderPanel(): JSX.Element {
    switch (this.state.tab) {
      case 'columns': return this.renderColumns();
      case 'filters': return this.state.visual ? this.renderFilters() : this.renderQueryGuard();
      case 'sorting': return this.state.visual ? this.renderOrders(false) : this.renderQueryGuard();
      case 'grouping': return this.state.visual ? this.renderOrders(true) : this.renderQueryGuard();
      case 'settings': return <div className="sim-view-settings">
        {this.text(strings.ViewName, this.state.view.title, title => { const view = clone(this.state.view); view.title = title; this.setState({ view, error: '' }); })}
        {this.text(strings.ViewItemsPerPage, String(this.state.view.rowLimit), value => {
          const view = clone(this.state.view); view.rowLimit = Number(value); this.setState({ view, error: '' });
        }, 'number')}
        <p className="sim-note">{strings.ViewSettingsHelp}</p>
      </div>;
      case 'advanced': return <div><p className="sim-note">{strings.ViewAdvancedHelp}</p>
        <label className="sim-input">{strings.Caml}<textarea className="sim-json" value={this.query()} onChange={event => {
          const view = clone(this.state.view); view.query = event.currentTarget.value;
          this.setState({ view, visual: false, queryChanged: true, replaceConfirmed: false, error: '' });
        }} /></label>
        {!this.state.visual && this.renderQueryGuard()}
      </div>;
    }
  }
  private keyDown(event: React.KeyboardEvent<HTMLDivElement>): void {
    if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); this.props.onCancel(); }
    if (event.key !== 'Tab') { return; }
    const nodes = this.dialog.querySelectorAll('button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex="0"]');
    const controls: HTMLElement[] = [];
    for (let index = 0; index < nodes.length; index++) {
      const node = nodes[index] as HTMLElement;
      if (node.getAttribute('tabindex') !== '-1' && node.getClientRects().length) { controls.push(node); }
    }
    if (!controls.length) { event.preventDefault(); this.dialog.focus(); return; }
    const first = controls[0]; const last = controls[controls.length - 1];
    if (event.shiftKey && (document.activeElement === first || document.activeElement === this.dialog)) { event.preventDefault(); last.focus(); } else if (!event.shiftKey && (document.activeElement === last || document.activeElement === this.dialog)) { event.preventDefault(); first.focus(); }
  }
  public render(): JSX.Element {
    const tabs = this.tabs();
    return <div className="sim-view-backdrop">
      <div className="sim-view-dialog" role="dialog" aria-modal="true" aria-labelledby={this.id + '-title'} aria-describedby={this.id + '-help'}
        tabIndex={-1} ref={dialog => this.dialog = dialog} onKeyDown={event => this.keyDown(event)}>
        <header className="sim-dialog-header"><h2 id={this.id + '-title'}>{strings.ViewDesignerTitle}: {this.state.view.title}</h2>
          {dialogCloseButton(this.props.onCancel)}</header>
        <p id={this.id + '-help'} className="sim-note">{strings.ViewDraftHelp}</p>
        {this.state.error && <p className="sim-error" role="alert">{this.state.error}</p>}
        <div className="sim-tabs" role="tablist" aria-label={strings.ViewDesignerSections}>
          {tabs.map((tab, index) => {
            const button = this.button(tab.label, tab.icon, () => this.setState({ tab: tab.key }));
            return React.cloneElement(button, {
            className: button.props.className + ' sim-tab',
            key: tab.key, role: 'tab', id: this.id + '-tab-' + tab.key, 'aria-controls': this.id + '-panel-' + tab.key,
            'aria-selected': this.state.tab === tab.key, tabIndex: this.state.tab === tab.key ? 0 : -1,
            ref: (tabButton: HTMLButtonElement) => this.tabButtons[tab.key] = tabButton,
            onKeyDown: (event: React.KeyboardEvent<HTMLButtonElement>) => {
              let next = index;
              if (event.key === 'ArrowRight') { next = (index + 1) % tabs.length; } else if (event.key === 'ArrowLeft') { next = (index + tabs.length - 1) % tabs.length; } else if (event.key === 'Home') { next = 0; } else if (event.key === 'End') { next = tabs.length - 1; } else { return; }
              event.preventDefault(); this.setState({ tab: tabs[next].key }, () => this.tabButtons[tabs[next].key].focus());
            }
          });
          })}
        </div>
        <div className="sim-view-body">
          <fieldset disabled={this.props.disabled} className="sim-view-panel" role="tabpanel" id={this.id + '-panel-' + this.state.tab}
            aria-labelledby={this.id + '-tab-' + this.state.tab}>{this.renderPanel()}</fieldset>
        </div>
        <footer className="sim-toolbar">
          {this.button(strings.ViewSave, 'Save', () => this.save())}
          {this.props.renderButton(strings.ViewCancel, 'Cancel', () => this.props.onCancel())}
        </footer>
      </div>
    </div>;
  }
}
