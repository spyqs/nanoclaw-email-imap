/**
 * Email MCP Server for NanoClaw
 * Provides IMAP read/search and SMTP send tools to container agents.
 * Reads credentials from environment variables.
 */

import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { ImapFlow } from 'imapflow';
import nodemailer from 'nodemailer';

const IMAP_HOST = process.env.EMAIL_IMAP_HOST || 'imap.gmail.com';
const IMAP_PORT = parseInt(process.env.EMAIL_IMAP_PORT || '993', 10);
const IMAP_USER = process.env.EMAIL_IMAP_USER || '';
const IMAP_PASS = process.env.EMAIL_IMAP_PASS || '';

const SMTP_HOST = process.env.EMAIL_SMTP_HOST || 'smtp.gmail.com';
const SMTP_PORT = parseInt(process.env.EMAIL_SMTP_PORT || '587', 10);
const SMTP_USER = process.env.EMAIL_SMTP_USER || '';
const SMTP_PASS = process.env.EMAIL_SMTP_PASS || '';
const FROM_ADDRESS = process.env.EMAIL_FROM_ADDRESS || SMTP_USER;

function getImapClient(): ImapFlow {
  return new ImapFlow({
    host: IMAP_HOST,
    port: IMAP_PORT,
    secure: IMAP_PORT === 993,
    auth: { user: IMAP_USER, pass: IMAP_PASS },
    logger: false,
  });
}

function getSmtpTransport() {
  return nodemailer.createTransport({
    host: SMTP_HOST,
    port: SMTP_PORT,
    secure: SMTP_PORT === 465,
    auth: { user: SMTP_USER, pass: SMTP_PASS },
  });
}

function extractText(parsed: { text?: string | false; html?: string | false }): string {
  if (parsed.text) return parsed.text;
  if (parsed.html) {
    return parsed.html
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/p>/gi, '\n\n')
      .replace(/<[^>]+>/g, '')
      .replace(/&nbsp;/g, ' ')
      .replace(/&amp;/g, '&')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&#39;/g, "'")
      .replace(/&quot;/g, '"')
      .trim();
  }
  return '(no text content)';
}

const ok = <T>(v: T | false): v is T => v !== false;

const server = new McpServer({
  name: 'email',
  version: '1.0.0',
});

server.tool(
  'read_inbox',
  'Read recent emails from the inbox. Returns subject, sender, date, and a preview of each email.',
  {
    limit: z.number().optional().describe('Max emails to return (default: 10)'),
    unread_only: z.boolean().optional().describe('Only return unread emails (default: true)'),
  },
  async (args) => {
    const limit = args.limit || 10;
    const unreadOnly = args.unread_only !== false;

    const client = getImapClient();
    try {
      await client.connect();
      const lock = await client.getMailboxLock('INBOX');

      try {
        const searchCriteria = unreadOnly ? { seen: false } : { all: true };
        const result = await client.search(searchCriteria, { uid: true });
        const uids = ok(result) ? result : [];

        if (uids.length === 0) {
          return { content: [{ type: 'text' as const, text: unreadOnly ? 'No unread emails.' : 'Inbox is empty.' }] };
        }

        const recentUids = uids.slice(-limit).reverse();
        const emails: string[] = [];

        for (const uid of recentUids) {
          const msg = await client.fetchOne(String(uid), {
            envelope: true,
            source: true,
            uid: true,
          });

          if (!ok(msg) || !msg.envelope) continue;

          const env = msg.envelope;
          const from = env.from?.[0]
            ? `${env.from[0].name || ''} <${env.from[0].address || ''}>`.trim()
            : 'Unknown';
          const subject = env.subject || '(no subject)';
          const date = env.date ? new Date(env.date).toLocaleString() : 'Unknown date';
          const messageId = env.messageId || '';

          let preview = '';
          if (msg.source) {
            const { simpleParser } = await import('mailparser');
            const parsed = await simpleParser(msg.source);
            const text = extractText(parsed);
            preview = text.slice(0, 300);
            if (text.length > 300) preview += '...';
          }

          emails.push(
            `---\nUID: ${uid}\nFrom: ${from}\nSubject: ${subject}\nDate: ${date}\nMessage-ID: ${messageId}\n\n${preview}`
          );
        }

        return { content: [{ type: 'text' as const, text: emails.join('\n\n') }] };
      } finally {
        lock.release();
      }
    } catch (err) {
      return {
        content: [{ type: 'text' as const, text: `IMAP error: ${err instanceof Error ? err.message : String(err)}` }],
        isError: true,
      };
    } finally {
      try { await client.logout(); } catch { /* ignore */ }
    }
  },
);

server.tool(
  'read_email',
  'Read the full content of a specific email by UID.',
  {
    uid: z.number().describe('The email UID (from read_inbox results)'),
  },
  async (args) => {
    const client = getImapClient();
    try {
      await client.connect();
      const lock = await client.getMailboxLock('INBOX');

      try {
        const msg = await client.fetchOne(String(args.uid), {
          envelope: true,
          source: true,
          uid: true,
        });

        if (!ok(msg) || !msg.source) {
          return { content: [{ type: 'text' as const, text: `Email UID ${args.uid} not found.` }], isError: true };
        }

        const { simpleParser } = await import('mailparser');
        const parsed = await simpleParser(msg.source);

        const env = msg.envelope;
        const from = env?.from?.[0]
          ? `${env.from[0].name || ''} <${env.from[0].address || ''}>`.trim()
          : 'Unknown';
        const to = env?.to?.map((a) => a.address).join(', ') || 'Unknown';
        const subject = env?.subject || '(no subject)';
        const date = env?.date ? new Date(env.date).toLocaleString() : 'Unknown';
        const messageId = env?.messageId || '';
        const text = extractText(parsed);

        return {
          content: [{
            type: 'text' as const,
            text: `From: ${from}\nTo: ${to}\nSubject: ${subject}\nDate: ${date}\nMessage-ID: ${messageId}\n\n${text}`,
          }],
        };
      } finally {
        lock.release();
      }
    } catch (err) {
      return {
        content: [{ type: 'text' as const, text: `IMAP error: ${err instanceof Error ? err.message : String(err)}` }],
        isError: true,
      };
    } finally {
      try { await client.logout(); } catch { /* ignore */ }
    }
  },
);

server.tool(
  'search_email',
  'Search emails by keyword, sender, or date range.',
  {
    from: z.string().optional().describe('Filter by sender email/name'),
    subject: z.string().optional().describe('Filter by subject keyword'),
    since: z.string().optional().describe('Emails since date (YYYY-MM-DD)'),
    before: z.string().optional().describe('Emails before date (YYYY-MM-DD)'),
    keyword: z.string().optional().describe('Search in email body/subject'),
    limit: z.number().optional().describe('Max results (default: 10)'),
  },
  async (args) => {
    const limit = args.limit || 10;
    const client = getImapClient();

    try {
      await client.connect();
      const lock = await client.getMailboxLock('INBOX');

      try {
        const criteria: Record<string, unknown> = {};
        if (args.from) criteria.from = args.from;
        if (args.subject) criteria.subject = args.subject;
        if (args.since) criteria.since = args.since;
        if (args.before) criteria.before = args.before;
        if (args.keyword) criteria.body = args.keyword;

        if (Object.keys(criteria).length === 0) {
          criteria.all = true;
        }

        const result = await client.search(criteria, { uid: true });
        const uids = ok(result) ? result : [];

        if (uids.length === 0) {
          return { content: [{ type: 'text' as const, text: 'No emails match the search criteria.' }] };
        }

        const recentUids = uids.slice(-limit).reverse();
        const emails: string[] = [];

        for (const uid of recentUids) {
          const msg = await client.fetchOne(String(uid), { envelope: true, uid: true });
          if (!ok(msg) || !msg.envelope) continue;

          const env = msg.envelope;
          const from = env.from?.[0]?.address || 'Unknown';
          const subject = env.subject || '(no subject)';
          const date = env.date ? new Date(env.date).toLocaleDateString() : '?';

          emails.push(`UID: ${uid} | ${date} | ${from} | ${subject}`);
        }

        return { content: [{ type: 'text' as const, text: `Found ${uids.length} emails (showing ${recentUids.length}):\n\n${emails.join('\n')}` }] };
      } finally {
        lock.release();
      }
    } catch (err) {
      return {
        content: [{ type: 'text' as const, text: `Search error: ${err instanceof Error ? err.message : String(err)}` }],
        isError: true,
      };
    } finally {
      try { await client.logout(); } catch { /* ignore */ }
    }
  },
);

server.tool(
  'send_email',
  'Send a new email or reply to an existing one.',
  {
    to: z.string().describe('Recipient email address'),
    subject: z.string().describe('Email subject'),
    body: z.string().describe('Email body (plain text)'),
    in_reply_to: z.string().optional().describe('Message-ID to reply to (for threading)'),
    cc: z.string().optional().describe('CC recipients (comma-separated)'),
  },
  async (args) => {
    try {
      const transport = getSmtpTransport();

      const mailOptions: nodemailer.SendMailOptions = {
        from: FROM_ADDRESS,
        to: args.to,
        subject: args.subject,
        text: args.body,
      };

      if (args.cc) mailOptions.cc = args.cc;

      if (args.in_reply_to) {
        mailOptions.inReplyTo = args.in_reply_to;
        mailOptions.references = args.in_reply_to;
        if (!args.subject.toLowerCase().startsWith('re:')) {
          mailOptions.subject = `Re: ${args.subject}`;
        }
      }

      const info = await transport.sendMail(mailOptions);
      await transport.close();

      return {
        content: [{ type: 'text' as const, text: `Email sent successfully. Message ID: ${info.messageId}` }],
      };
    } catch (err) {
      return {
        content: [{ type: 'text' as const, text: `SMTP error: ${err instanceof Error ? err.message : String(err)}` }],
        isError: true,
      };
    }
  },
);

// Start the stdio transport
const stdioTransport = new StdioServerTransport();
await server.connect(stdioTransport);
