import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ControlVersionFinding } from '../pageControlVersions';

export function PageControlVersionTable(props: { findings: ControlVersionFinding[]; target: string }): JSX.Element {
  if (!props.findings || !props.findings.length) { return <span />; }
  const labels = { matched: strings.ControlVersionMatched, missing: strings.ControlVersionMissing,
    lower: strings.ControlVersionLower, higher: strings.ControlVersionHigher, unverified: strings.ControlVersionUnverified };
  return <section><h3>{strings.WebPartVersions}</h3><p>{props.target}</p>
    <div className="sim-table-scroll"><table><thead><tr><th>{strings.PageControl}</th><th>{strings.CapturedComponentVersion}</th>
      <th>{strings.TargetComponentVersion}</th><th>{strings.Pages}</th><th>{strings.Status}</th></tr></thead>
      <tbody>{props.findings.map((finding, index) => <tr key={finding.pageId + ':' + finding.id + ':' + index}
        className={finding.status === 'missing' || finding.status === 'lower' ? 'sim-control-version-alert' :
          finding.status === 'higher' || finding.status === 'unverified' ? 'sim-control-version-warning' : ''}>
        <td>{finding.title}<br /><code>{finding.id}</code></td><td>{finding.requiredVersion || strings.ControlVersionUnverified}</td>
        <td>{finding.targetVersion || strings.ControlVersionUnverified}</td><td>{finding.pageTitle}</td>
        <td><strong>{labels[finding.status]}</strong><p>{finding.message}</p></td>
      </tr>)}</tbody></table></div></section>;
}
