export function insertSignature(html: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const item = Office.context.mailbox?.item;
    if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) { reject(new Error('Open an email draft to insert a signature.')); return; }
    const body = item.body as Office.Body & { setSignatureAsync?: (data: string, options: Office.CoercionTypeOptions, callback: (result: Office.AsyncResult<void>) => void) => void };
    if (typeof body.setSignatureAsync !== 'function' || !Office.context.requirements.isSetSupported('Mailbox', '1.10')) {
      reject(new Error('Signature replacement is unavailable in this Outlook version. Update Outlook to use safe signature insertion.')); return;
    }
    body.getTypeAsync((typeResult) => {
      if (typeResult.status === Office.AsyncResultStatus.Failed) { reject(new Error('Could not check the message format.')); return; }
      if (typeResult.value !== Office.CoercionType.Html) { reject(new Error('This draft is plain text. Switch it to HTML format to insert the visual signature.')); return; }
      body.setSignatureAsync!(html, { coercionType: Office.CoercionType.Html }, (result) => {
        if (result.status === Office.AsyncResultStatus.Failed) reject(new Error(result.error.message || 'Outlook could not insert the signature.'));
        else resolve();
      });
    });
  });
}
