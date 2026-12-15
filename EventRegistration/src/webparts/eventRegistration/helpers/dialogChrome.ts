export function installDialogChrome(ownerDocument: Document, embedded: boolean, search: string): HTMLStyleElement {
  if (!embedded || !search.replace(/^\?/, '').split('&').some(function(part: string): boolean {
    return /^IsDlg=1$/i.test(part);
  })) {
    return undefined;
  }
  var style = ownerDocument.createElement('style');
  style.setAttribute('data-spse-dialog-chrome', 'true');
  style.textContent = [
    '#SuiteNavWrapper, #SuiteNavPlaceHolder, #O365_NavHeader, #suiteBarDelta, #suiteBarTop, #suiteBar,',
    '#s4-ribbonrow, #s4-titlerow, #sideNavBox, #DeltaTopNavigation,',
    '#spSiteHeader, #spLeftNav, #sp-appBar, #spCommandBar,',
    '[data-automation-id="pageHeader"], [data-automation-id="pageCommandBar"],',
    '[data-automation-id="TitleRegion"] { display: none !important; }',
    'html, body, #s4-workspace, #s4-bodyContainer { min-width: 0 !important; }',
    '#s4-workspace { height: auto !important; overflow: visible !important; }',
    '#contentRow { padding-top: 0 !important; }',
    '#contentBox { margin: 0 !important; min-width: 0 !important; }',
    '#spPageCanvasContent { padding-top: 0 !important; }'
  ].join('\n');
  ownerDocument.head.appendChild(style);
  return style;
}
