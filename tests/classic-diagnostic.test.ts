import { describe, expect, it } from 'vitest';
import { escapeClassicDiagnosticHtml, renderClassicDiagnosticFailure, renderClassicDiagnosticSuccess } from '../src/classic-diagnostics/signature';

describe('Classic Outlook diagnostic signature', () => {
  it('escapes all dynamic Graph fields before adding HTML line breaks', () => {
    expect(renderClassicDiagnosticSuccess({
      displayName: '<Ada & "Bob">',
      jobTitle: "R&D's lead",
      department: 'Engineering'
    })).toBe('<div>Zignero – Classic Outlook NAA &amp; Graph test successful<br>&lt;Ada &amp; &quot;Bob&quot;&gt;<br>R&amp;D&#39;s lead<br>Engineering</div>');
  });

  it('omits empty Graph fields and keeps the diagnostic message escaped', () => {
    expect(renderClassicDiagnosticSuccess({ displayName: '  ', department: 'Research' }))
      .toBe('<div>Zignero – Classic Outlook NAA &amp; Graph test successful<br>Research</div>');
    expect(renderClassicDiagnosticFailure('Zignero – Graph request failed'))
      .toBe('<div>Zignero – Graph request failed</div>');
    expect(escapeClassicDiagnosticHtml('A & B')).toBe('A &amp; B');
  });
});
