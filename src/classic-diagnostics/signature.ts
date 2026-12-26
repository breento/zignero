export interface ClassicDiagnosticProfile {
  displayName?: string;
  jobTitle?: string;
  department?: string;
}

export function escapeClassicDiagnosticHtml(value: string): string {
  return value.replace(/[&<>"']/g, (character) => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;'
  })[character] ?? character);
}

export function renderClassicDiagnosticSuccess(profile: ClassicDiagnosticProfile): string {
  const lines = [
    'Zignero – Classic Outlook NAA & Graph test successful',
    profile.displayName,
    profile.jobTitle,
    profile.department
  ].filter((value): value is string => typeof value === 'string' && value.trim().length > 0);

  return `<div>${lines.map(escapeClassicDiagnosticHtml).join('<br>')}</div>`;
}

export function renderClassicDiagnosticFailure(message: string): string {
  return `<div>${escapeClassicDiagnosticHtml(message)}</div>`;
}
