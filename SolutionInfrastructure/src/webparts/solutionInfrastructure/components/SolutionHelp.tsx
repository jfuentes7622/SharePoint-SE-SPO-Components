import * as React from 'react';
import { newId } from '../engine';
import { enUsSolutionHelp, ISolutionHelpContent, ISolutionHelpFeatures, ISolutionHelpSection, SolutionHelpRole, solutionHelpSections } from '../solutionHelpContent';
import { ManagerDialog } from './ManagerDialog';
import './Manager.css';
import './SolutionHelp.css';

export interface ISolutionHelpProps {
  open: boolean;
  role: SolutionHelpRole;
  onClose: () => void;
  buttonDisplayMode?: string;
  content?: ISolutionHelpContent;
  features?: ISolutionHelpFeatures;
  onOpenDocumentation?: () => void;
}
export interface ISolutionHelpState { query: string; sectionId: string; }

export class SolutionHelp extends React.Component<ISolutionHelpProps, ISolutionHelpState> {
  private readonly id: string = 'sim-help-' + newId();
  private returnFocus: HTMLElement;
  private heading: HTMLHeadingElement;
  private searchInput: HTMLInputElement;

  public constructor(props: ISolutionHelpProps) {
    super(props);
    this.state = { query: '', sectionId: '' };
  }
  public componentWillMount(): void {
    if (this.props.open) { this.captureFocus(); }
  }
  public componentWillReceiveProps(next: ISolutionHelpProps): void {
    if (next.open && !this.props.open) { this.captureFocus(); }
    if (next.role !== this.props.role || next.content !== this.props.content || next.open && !this.props.open) {
      this.setState({ query: '', sectionId: '' });
    }
  }
  public componentDidUpdate(previous: ISolutionHelpProps): void {
    if (previous.open && !this.props.open) { this.restoreFocus(); }
  }
  public componentWillUnmount(): void { this.restoreFocus(true); }
  private captureFocus(): void {
    if (typeof document !== 'undefined') { this.returnFocus = document.activeElement as HTMLElement; }
  }
  private restoreFocus(deferred: boolean = false): void {
    const control = this.returnFocus;
    this.returnFocus = undefined;
    const restore = (): void => {
      if (control && control.ownerDocument.documentElement.contains(control)) { control.focus(); }
    };
    // Let ManagerDialog remove its focus trap before an open Help component is unmounted.
    if (deferred && control && control.ownerDocument.defaultView) {
      control.ownerDocument.defaultView.setTimeout(restore, 0);
    } else { restore(); }
  }
  private button(label: string, icon: string, action: () => void, current?: boolean): JSX.Element {
    const mode = this.props.buttonDisplayMode || 'text';
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={label} aria-label={label} aria-current={current ? 'true' : undefined} onClick={action}>
      {mode === 'text' ? label : <span className="gc-command-content">
        <i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true"></i>
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span>
      </span>}
    </button>;
  }
  private selectSection(id: string): void {
    this.setState({ sectionId: id }, () => { if (this.heading) { this.heading.focus(); } });
  }
  private followRelated(id: string): void {
    this.setState({ query: '', sectionId: id }, () => { if (this.heading) { this.heading.focus(); } });
  }
  private list(title: string, entries: string[], ordered: boolean): JSX.Element {
    return <div><h4>{title}</h4>{ordered ?
      <ol>{entries.map((text, index) => <li key={index}>{text}</li>)}</ol> :
      <ul>{entries.map((text, index) => <li key={index}>{text}</li>)}</ul>}</div>;
  }
  private workflow(content: ISolutionHelpContent): JSX.Element {
    const steps = this.props.role === 'manager' ? content.managerFlow : content.reporterFlow;
    return <figure className="sim-help-workflow">
      <figcaption>{content.workflow + ': ' + content.illustration}</figcaption>
      <div>
        <svg viewBox={'0 0 64 ' + steps.length * 52} role="img" aria-label={content.workflow + ': ' + steps.join(' → ')}>
          <title>{content.workflow}</title>
          {steps.map((text, index) => <g key={index}>
            {index > 0 && <path d={'M32 ' + (index * 52 - 10) + ' v12 l-4 -5 m4 5 l4 -5'} fill="none" stroke="currentColor" />}
            <rect x="12" y={index * 52 + 6} width="40" height="32" rx="3" fill="none" stroke="currentColor" />
            <text x="32" y={index * 52 + 28} textAnchor="middle" fill="currentColor">{index + 1}</text>
          </g>)}
        </svg>
        <ol>{steps.map((text, index) => <li key={index}>{text}</li>)}</ol>
      </div>
    </figure>;
  }
  private section(section: ISolutionHelpSection, content: ISolutionHelpContent, available: ISolutionHelpSection[]): JSX.Element {
    const related = available.filter(candidate => section.related.indexOf(candidate.id) >= 0);
    return <article className="sim-help-article" aria-labelledby={this.id + '-section'}>
      <h3 id={this.id + '-section'} tabIndex={-1} ref={heading => this.heading = heading}>{section.title}</h3>
      {this.list(content.prerequisites, section.prerequisites, false)}
      {this.list(content.steps, section.steps, true)}
      {this.list(content.limitations, section.limitations, false)}
      {!!related.length && <div><h4>{content.related}</h4><div className="sim-help-related">
        {related.map(candidate => <span key={candidate.id}>{this.button(candidate.title, 'Help', () => this.followRelated(candidate.id))}</span>)}
      </div></div>}
    </article>;
  }
  public render(): JSX.Element {
    const content = this.props.content || enUsSolutionHelp;
    const available = solutionHelpSections(content, this.props.role, this.props.features);
    const matches = solutionHelpSections(content, this.props.role, this.props.features, this.state.query);
    const selected = matches.filter(section => section.id === this.state.sectionId)[0] || matches[0];
    return <div className="sim-manager sim-help-root">
      {this.props.open && <ManagerDialog title={this.props.role === 'manager' ? content.managerTitle : content.reporterTitle}
        help={content.introduction} className="sim-help-dialog" onClose={this.props.onClose}>
        <div className="sim-help-scroll">
          <div className="sim-help-search">
            <label htmlFor={this.id + '-search'}>{content.search}</label>
            <input id={this.id + '-search'} type="search" value={this.state.query} ref={input => this.searchInput = input}
              onChange={event => this.setState({ query: event.currentTarget.value, sectionId: '' })} />
            {this.button(content.clearSearch, 'Clear', () => {
              this.setState({ query: '', sectionId: '' }, () => { if (this.searchInput) { this.searchInput.focus(); } });
            })}
          </div>
          <p role="status" aria-live="polite" aria-atomic="true">{content.results + ': ' + matches.length}</p>
          <div className="sim-help-layout">
            <nav aria-label={content.navigation}><ul>{matches.map(section => <li key={section.id}>
              {this.button(section.title, 'Help', () => this.selectSection(section.id), !!selected && section.id === selected.id)}
            </li>)}</ul></nav>
            <div className="sim-help-content">{selected ? this.section(selected, content, available) :
              <p>{content.noResults}</p>}</div>
          </div>
          {this.workflow(content)}
        </div>
        <footer className="sim-help-footer">
          {this.props.onOpenDocumentation && this.button(content.documentation, 'Documentation', this.props.onOpenDocumentation)}
          {this.button(content.close, 'Cancel', this.props.onClose)}
        </footer>
      </ManagerDialog>}
    </div>;
  }
}
