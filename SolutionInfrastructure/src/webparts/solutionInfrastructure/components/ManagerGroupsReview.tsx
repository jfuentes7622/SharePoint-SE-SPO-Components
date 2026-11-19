import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ManagerGroupsReview as Review } from '../ManagerGroups';
export interface IManagerGroupsReviewProps {
  review: Review; disabled: boolean; onMapping: (kind: string, id?: number) => void;
}
export function ManagerGroupsReview(props: IManagerGroupsReviewProps): JSX.Element {
  return <section><h4>{strings.GroupsReview}</h4>
    <p>{strings.GroupsInitializeHelp}</p>
    <p>{strings.GroupsSeedUser}: <strong>{props.review.administrator.title}</strong></p>
    {!!props.review.blockers.length && <ul className="sim-error">{props.review.blockers.map((value, index) => <li key={String(index)}>{value}</li>)}</ul>}
    {props.review.groups.map(group => <div key={group.kind}>
      <p><strong>{group.group ? group.group.Title : group.name}</strong>: {group.group ? strings.GroupsReuse : strings.GroupsCreate}</p>
      <details><summary>{strings.GroupsCurrentMembers} ({group.members.length})</summary>
        <ul>{group.members.map(member => <li key={member.Id}>{member.Title}</li>)}</ul>
      </details>
      <label className="sim-input">{strings.GroupsMapping}<select disabled={props.disabled} value={String(props.review.mappings[group.kind] || '')}
        onChange={event => props.onMapping(group.kind, event.currentTarget.value ? Number(event.currentTarget.value) : undefined)}>
        <option value="" aria-selected={!props.review.mappings[group.kind]}>{strings.GroupsAutomatic}</option>
        {group.candidates.map(candidate => <option key={candidate.Id} value={String(candidate.Id)}
          aria-selected={props.review.mappings[group.kind] === candidate.Id}>{candidate.Title}</option>)}
      </select></label>
    </div>)}
  </section>;
}
