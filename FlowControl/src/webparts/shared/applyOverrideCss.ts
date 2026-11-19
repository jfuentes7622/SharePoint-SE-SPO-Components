export function applyOverrideCss(value: string, instanceId: string): void {
  const id = 'spse-flow-override-css-' + instanceId;
  const current = document.getElementById(id) as HTMLLinkElement;
  if (current && current.getAttribute('data-source-url') === value) {
    return;
  }
  if (current && current.parentNode) {
    current.parentNode.removeChild(current);
  }
  if (!value.trim()) {
    return;
  }
  const url = new URL(value, window.location.href);
  if (url.protocol !== 'https:' && url.protocol !== 'http:') {
    throw new Error('Override CSS requires an HTTP or HTTPS stylesheet URL.');
  }
  const link = document.createElement('link');
  link.id = id;
  link.rel = 'stylesheet';
  link.href = url.href;
  link.setAttribute('data-source-url', value);
  link.onerror = (): void => {
    console.error('[FlowControlWebPart] Unable to load the configured override stylesheet.');
  };
  document.head.appendChild(link);
}
