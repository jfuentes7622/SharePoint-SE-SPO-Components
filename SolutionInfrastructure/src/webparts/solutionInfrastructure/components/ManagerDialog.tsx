import * as React from 'react';
import * as ReactDOM from 'react-dom';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { newId } from '../engine';

export interface IManagerDialogProps { title: string; help: string; className: string; onClose: () => void; children?: React.ReactNode; }

export function dialogCloseButton(onClose: () => void): JSX.Element {
  return <button type="button" className="gc-command-button gc-command-button-icon-only sim-dialog-close"
    title={strings.DialogClose} aria-label={strings.DialogClose} onClick={onClose}>
    <span className="gc-command-content"><svg className="sim-close-icon" viewBox="0 0 24 24" width="24" height="24" focusable="false" aria-hidden="true">
      <path d="M5 5L19 19M19 5L5 19" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
    </svg>
      <span className="gc-visually-hidden">{strings.DialogClose}</span></span>
  </button>;
}

export class ManagerDialog extends React.Component<IManagerDialogProps, {}> {
  private readonly id: string = 'sim-dialog-' + newId();
  private dialog: HTMLDivElement;
  private active(): boolean {
    const dialogs = document.querySelectorAll('.sim-managed-dialog');
    return !document.querySelector('.sim-busy-overlay') && dialogs[dialogs.length - 1] === this.dialog;
  }
  private focus = (event: FocusEvent): void => {
    if (this.active() && !this.dialog.contains(event.target as Node)) { this.dialog.focus(); }
  }
  private keyDown = (event: KeyboardEvent): void => {
    if (!this.active()) { return; }
    if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); this.props.onClose(); return; }
    if (event.key !== 'Tab') { return; }
    const nodes = this.dialog.querySelectorAll('button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), summary, [tabindex="0"]');
    const controls: HTMLElement[] = [];
    for (let index = 0; index < nodes.length; index++) {
      const control = nodes[index] as HTMLElement;
      if (control.getClientRects().length) { controls.push(control); }
    }
    const first = controls[0]; const last = controls[controls.length - 1];
    if (!first) { event.preventDefault(); this.dialog.focus(); return; }
    if (event.shiftKey && (document.activeElement === first || document.activeElement === this.dialog)) {
      event.preventDefault(); last.focus();
    } else if (!event.shiftKey && (document.activeElement === last || document.activeElement === this.dialog)) {
      event.preventDefault(); first.focus();
    }
  }

  public componentDidMount(): void {
    document.body.classList.add('sim-modal-open');
    document.addEventListener('focusin', this.focus, true);
    document.addEventListener('keydown', this.keyDown, true);
    if (this.active()) { this.dialog.focus(); }
  }
  public componentWillUnmount(): void {
    document.removeEventListener('focusin', this.focus, true);
    document.removeEventListener('keydown', this.keyDown, true);
    const dialogs = document.querySelectorAll('.sim-managed-dialog');
    let remaining: HTMLElement;
    for (let index = 0; index < dialogs.length; index++) {
      if (dialogs[index] !== this.dialog) { remaining = dialogs[index] as HTMLElement; }
    }
    if (!remaining) { document.body.classList.remove('sim-modal-open'); } else if (!document.querySelector('.sim-busy-overlay')) { remaining.focus(); }
  }
  public render(): JSX.Element {
    return <div className="sim-view-backdrop">
      <div className={'sim-view-dialog sim-managed-dialog ' + this.props.className} role="dialog" aria-modal="true" tabIndex={-1}
        aria-labelledby={this.id + '-title'} aria-describedby={this.id + '-help'} ref={dialog => this.dialog = dialog}>
        <header className="sim-dialog-header"><h2 id={this.id + '-title'}>{this.props.title}</h2>
          {dialogCloseButton(this.props.onClose)}</header>
        <p id={this.id + '-help'}>{this.props.help}</p>
        {this.props.children}
      </div>
    </div>;
  }
}

export interface IManagerModalProps extends IManagerDialogProps { useSiteTheme?: boolean; returnFocus?: HTMLElement; }
export class ManagerModal extends React.Component<IManagerModalProps, {}> {
  private host: HTMLDivElement;
  private returnFocus: HTMLElement;
  public componentDidMount(): void {
    this.returnFocus = this.props.returnFocus || document.activeElement as HTMLElement;
    this.host = document.createElement('div');
    document.body.appendChild(this.host);
    this.componentDidUpdate();
  }
  public componentDidUpdate(): void {
    this.host.className = 'sim-manager sim-modal-host' + (this.props.useSiteTheme ? ' sim-site-theme' : '');
    ReactDOM.render(<ManagerDialog title={this.props.title} help={this.props.help} className={this.props.className}
      onClose={this.props.onClose}>{this.props.children}</ManagerDialog>, this.host);
  }
  public componentWillUnmount(): void {
    ReactDOM.unmountComponentAtNode(this.host);
    if (this.host.parentNode) { this.host.parentNode.removeChild(this.host); }
    if (this.returnFocus && document.documentElement.contains(this.returnFocus) && !this.returnFocus.hasAttribute('disabled')) {
      this.returnFocus.focus();
    }
  }
  public render(): JSX.Element { return <span />; }
}
