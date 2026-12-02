import { msGraph } from "./env.js";
import { getGraphAccessToken } from "./graphAuth.js";

// Sends mail as the info@structurology.com mailbox via Microsoft Graph
// (app-only), instead of SMTP — avoids Microsoft's basic-auth SMTP AUTH
// deprecation and the DKIM/SPF domain mismatch we got flagged for on Gmail.
const toRecipientList = (value) => {
  if (!value) return [];
  const entries = Array.isArray(value) ? value : [value];
  return entries
    .flatMap((entry) => String(entry).split(","))
    .map((address) => address.trim())
    .filter(Boolean)
    .map((address) => ({ emailAddress: { address } }));
};

const toGraphAttachment = ({ filename, content, contentType }) => ({
  "@odata.type": "#microsoft.graph.fileAttachment",
  name: filename,
  contentType,
  contentBytes: Buffer.isBuffer(content)
    ? content.toString("base64")
    : Buffer.from(content).toString("base64"),
});

export const getTransporter = async (userEmail) => ({
  sendMail: async ({ to, cc, bcc, subject, html, attachments }) => {
    if (!msGraph.mailUser) {
      throw new Error("Microsoft Graph mail is not configured: set MS_MAIL_USER");
    }

    const message = {
      subject,
      body: { contentType: "HTML", content: html },
      toRecipients: toRecipientList(to),
      ccRecipients: toRecipientList(cc),
      bccRecipients: toRecipientList(bcc),
    };

    if (attachments?.length) {
      message.attachments = attachments.map(toGraphAttachment);
    }

    const token = await getGraphAccessToken();
    if (userEmail) {
      const response = await fetch(
        `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(userEmail)}/sendMail`,
        {
          method: "POST",
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
          body: JSON.stringify({ message, saveToSentItems: true }),
        }
      );

      if (!response.ok) {
        throw new Error(`Failed to send email via Microsoft Graph: ${await response.text()}`);
      }
    } else {
      const response = await fetch(
        `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(msGraph.mailUser)}/sendMail`,
        {
          method: "POST",
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
          body: JSON.stringify({ message, saveToSentItems: true }),
        }
      );

      if (!response.ok) {
        throw new Error(`Failed to send email via Microsoft Graph: ${await response.text()}`);
      }
    }

  },
});
