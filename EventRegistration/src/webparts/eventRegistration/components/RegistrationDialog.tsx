import * as React from 'react';
import * as ReactDOM from 'react-dom';
import styles from './EventRegistration.module.scss';

export interface IRegistrationDialogProps {
  title: string;
  help: string;
  themeSource?: HTMLElement;
  onClose: () => void;
  children?: React.ReactNode;
}

var nextDialogId = 0;

export default class RegistrationDialog extends React.Component<IRegistrationDialogProps, {}> {
  private id: string = 'er-dialog-' + (++nextDialogId);
  private host: HTMLDivElement;
  private dialog: HTMLDivElement;
  private returnFocus: HTMLElement;
  private closing: boolean = false;
  private active(): boolean {
    var dialogs = document.querySelectorAll('[data-er-dialog]');
    return !this.closing && dialogs[dialogs.length - 1] === this.dialog;
  }
  private focus = (event: FocusEvent): void => {
    if (this.active() && !this.dialog.contains(event.target as Node)) { this.dialog.focus(); }
  }
  private keyDown = (event: KeyboardEvent): void => {
    if (!this.active()) { return; }
    if (event.key === 'Escape') {
      event.preventDefault(); event.stopPropagation(); this.props.onClose(); return;
    }
    if (event.key !== 'Tab') { return; }
    var nodes = this.dialog.querySelectorAll('button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), a[href], [tabindex="0"]');
    var controls: HTMLElement[] = [];
    for (var index = 0; index < nodes.length; index++) {
      var control = nodes[index] as HTMLElement;
      if (control.getClientRects().length) { controls.push(control); }
    }
    var first = controls[0]; var last = controls[controls.length - 1];
    if (!first) { event.preventDefault(); this.dialog.focus(); return; }
    if (event.shiftKey && (document.activeElement === first || document.activeElement === this.dialog)) {
      event.preventDefault(); last.focus();
    } else if (!event.shiftKey && (document.activeElement === last || document.activeElement === this.dialog)) {
      event.preventDefault(); first.focus();
    }
  }
  public componentDidMount(): void {
    this.returnFocus = document.activeElement as HTMLElement;
    this.host = document.createElement('div');
    this.host.className = styles.eventRegistration;
    document.body.appendChild(this.host);
    this.componentDidUpdate();
    document.body.classList.add(styles.dialogOpen);
    document.addEventListener('focus', this.focus, true);
    document.addEventListener('keydown', this.keyDown, true);
    this.dialog.focus();
  }
  public componentDidUpdate(): void {
    if (this.props.themeSource) {
      var theme = window.getComputedStyle(this.props.themeSource);
      ['background', 'text', 'accent', 'button-text', 'active', 'border', 'muted', 'table-header',
        'font', 'font-size', 'border-width', 'radius'].forEach((name): void => {
        this.host.style.setProperty('--er-' + name, theme.getPropertyValue('--er-' + name));
      });
    }
    ReactDOM.render(<div className={styles.dialogBackdrop}>
      <div className={styles.dialog} data-er-dialog="true" role="dialog" aria-modal="true" tabIndex={-1}
        aria-labelledby={this.id + '-title'} aria-describedby={this.id + '-help'} ref={(dialog): void => { this.dialog = dialog; }}>
        <header className={styles.dialogHeader}>
          <h2 id={this.id + '-title'}>{this.props.title}</h2>
          <button type="button" className={styles.dialogClose} title="Close" aria-label="Close" onClick={this.props.onClose}>
            <svg viewBox="0 0 24 24" width="24" height="24" focusable="false" aria-hidden="true">
              <path d="M5 5L19 19M19 5L5 19" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
            </svg>
          </button>
        </header>
        <p id={this.id + '-help'}>{this.props.help}</p>
        {this.props.children}
      </div>
    </div>, this.host);
  }
  public componentWillUnmount(): void {
    this.closing = true;
    document.removeEventListener('focus', this.focus, true);
    document.removeEventListener('keydown', this.keyDown, true);
    ReactDOM.unmountComponentAtNode(this.host);
    if (this.host.parentNode) { this.host.parentNode.removeChild(this.host); }
    if (!document.querySelector('[data-er-dialog]')) { document.body.classList.remove(styles.dialogOpen); }
    if (this.returnFocus && document.documentElement.contains(this.returnFocus) && !this.returnFocus.hasAttribute('disabled')) {
      this.returnFocus.focus();
    }
  }
  public render(): JSX.Element { return <span />; }
}
