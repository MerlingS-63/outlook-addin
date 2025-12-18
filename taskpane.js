Office.onReady(function() {
  const params = new URLSearchParams(window.location.search);

  const to = params.get("to")?.split(",") || [];
  const cc = params.get("cc")?.split(",") || [];
  const bcc = params.get("bcc")?.split(",") || [];
  const subject = params.get("subject") || "Kein Betreff";
  const body = params.get("body") || "Kein Inhalt";
  const attachmentUrl = params.get("attachmentUrl");
  const attachmentName = params.get("attachmentName") || "Anhang.txt";

  const attachments = attachmentUrl ? [{
    type: "file",
    name: attachmentName,
    url: attachmentUrl
  }] : [];

  Office.context.mailbox.displayNewMessageForm({
    toRecipients: to,
    ccRecipients: cc,
    bccRecipients: bcc,
    subject: subject,
    htmlBody: body,
    attachments: attachments
  });
});
