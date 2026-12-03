import * as React from 'react';
import { newId } from '../engine';

export interface ISectionTabsProps {
  label: string;
  disabled: boolean;
  sections: { key: string; title: string; content: React.ReactNode }[];
}
export interface ISectionTabsState { selected: string; focused: string; }
export class SectionTabs extends React.Component<ISectionTabsProps, ISectionTabsState> {
  private readonly identity: string = 'sim-sections-' + newId();
  private buttons: { [key: string]: HTMLButtonElement } = {};
  public constructor(props: ISectionTabsProps) {
    super(props);
    const first = props.sections[0].key;
    this.state = { selected: first, focused: first };
  }
  public render(): JSX.Element {
    const sections = this.props.sections;
    return <div>
      <div className="sim-tabs" role="tablist" aria-label={this.props.label}>
        {sections.map((section, index) => <button key={section.key} type="button" role="tab"
          className="gc-command-button" id={this.identity + '-tab-' + section.key}
          aria-label={section.title} title={section.title} aria-selected={this.state.selected === section.key}
          aria-controls={this.identity + '-panel-' + section.key}
          tabIndex={this.state.focused === section.key ? 0 : -1} disabled={this.props.disabled}
          ref={element => this.buttons[section.key] = element}
          onFocus={() => this.setState({ focused: section.key })}
          onClick={() => this.setState({ selected: section.key, focused: section.key })}
          onKeyDown={event => {
            const keys = ['ArrowLeft', 'ArrowRight', 'Home', 'End'];
            if (keys.indexOf(event.key) < 0 || this.props.disabled) { return; }
            event.preventDefault();
            const next = event.key === 'Home' ? 0 : event.key === 'End' ? sections.length - 1 :
              (index + (event.key === 'ArrowLeft' ? sections.length - 1 : 1)) % sections.length;
            const key = sections[next].key;
            this.setState({ focused: key }, () => this.buttons[key].focus());
          }}>{section.title}</button>)}
      </div>
      {sections.map(section => <div key={section.key} role="tabpanel"
        id={this.identity + '-panel-' + section.key} aria-labelledby={this.identity + '-tab-' + section.key}
        hidden={this.state.selected !== section.key} tabIndex={0}>{section.content}</div>)}
    </div>;
  }
}
