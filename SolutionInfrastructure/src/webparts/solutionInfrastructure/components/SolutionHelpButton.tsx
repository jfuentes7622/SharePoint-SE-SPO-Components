import * as React from 'react';
import * as ReactDOM from 'react-dom';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { SolutionHelp } from './SolutionHelp';
import { SolutionHelpRole } from '../solutionHelpContent';

export interface ISolutionHelpButtonProps { helpRole: SolutionHelpRole; buttonDisplayMode: string; disabled?: boolean; useSiteTheme?: boolean; }
export class SolutionHelpButton extends React.Component<ISolutionHelpButtonProps, {}> {
  private host: HTMLDivElement;
  public componentWillUnmount(): void { this.close(); }
  private close(): void {
    if (!this.host) { return; }
    ReactDOM.unmountComponentAtNode(this.host);
    if (this.host.parentNode) { this.host.parentNode.removeChild(this.host); }
    this.host = undefined;
  }
  private open(): void {
    if (!this.host) {
      this.host = document.createElement('div'); this.host.className = 'sim-manager sim-modal-host' + (this.props.useSiteTheme ? ' sim-site-theme' : '');
      document.body.appendChild(this.host);
    }
    ReactDOM.render(<SolutionHelp open={true} role={this.props.helpRole} buttonDisplayMode={this.props.buttonDisplayMode}
      features={{ reporterDocuments: true, centralTargets: true }} onClose={() => this.close()} />, this.host);
  }
  public render(): JSX.Element {
    const mode = this.props.buttonDisplayMode;
    return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
      title={strings.SolutionHelp} aria-label={strings.SolutionHelp} disabled={this.props.disabled} onClick={() => this.open()}>
      {mode === 'text' ? strings.SolutionHelp : <span className="gc-command-content"><svg viewBox="0 0 24 24" width="20" height="20" focusable="false" aria-hidden="true">
        <circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" strokeWidth="1.8" />
        <path d="M9 9a3 3 0 016 0c0 2-3 2-3 4m0 3v1" fill="none" stroke="currentColor" strokeWidth="1.8" />
      </svg>
        <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{strings.SolutionHelp}</span></span>}
    </button>;
  }
}
