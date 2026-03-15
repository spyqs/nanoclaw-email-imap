/**
 * Email IMAP Channel for NanoClaw
 * Polls an IMAP inbox for new emails and delivers them as messages.
 * Uses app passwords — no OAuth required.
 */

import { ImapFlow } from 'imapflow';

import { readEnvFile } from '../env.js';
import { logger } from '../logger.js';
import { registerChannel, ChannelOpts } from './registry.js';
import {
  Channel,
  OnChatMetadata,
  OnInboundMessage,
  RegisteredGroup,
} from '../types.js';

const DEFAULT_POLL_INTERVAL = 30_000; // 30 seconds

export interface EmailChannelOpts {
  onMessage: OnInboundMessage;
  onChatMetadata: OnChatMetadata;
  registeredGroups: () => Record<string, RegisteredGroup>;
}

export class EmailImapChannel implements Channel {
  name = 'email-imap';

  private opts: EmailChannelOpts;
  private imapHost: string;
  private imapPort: number;
  private imapUser: string;
  private imapPass: string;
  private pollInterval: number;
  private pollTimer: ReturnType<typeof setInterval> | null = null;
  private connected = false;
  private processedUids = new Set<number>();
  private allowFrom: string[];
  private targetJid: string | null;

  constructor(opts: EmailChannelOpts, config: {
    imapHost: string;
    imapPort: number;
    imapUser: string;
    imapPass: string;
    pollInterval?: number;
    allowFrom?: string[];
    targetJid?: string;
  }) {
    this.opts = opts;
    this.imapHost = config.imapHost;
    this.imapPort = config.imapPort;
    this.imapUser = config.imapUser;
    this.imapPass = config.imapPass;
    this.pollInterval = config.pollInterval || DEFAULT_POLL_INTERVAL;
    this.allowFrom = config.allowFrom || ['*'];
    this.targetJid = config.targetJid || null;
  }

  private getClient(): ImapFlow {
    return new ImapFlow({
      host: this.imapHost,
      port: this.imapPort,
      secure: this.imapPort === 993,
      auth: { user: this.imapUser, pass: this.imapPass },
      logger: false,
    });
  }

  async connect(): Promise<void> {
    // Test connection
    const client = this.getClient();
    try {
      await client.connect();
      logger.info(
        { host: this.imapHost, user: this.imapUser },
        'Email IMAP connected',
      );
      console.log(`\n  Email IMAP: ${this.imapUser}`);
      console.log(`  Polling every ${this.pollInterval / 1000}s\n`);
      await client.logout();
    } catch (err) {
      logger.error({ err }, 'Email IMAP connection failed');
      throw err;
    }

    this.connected = true;

    // Seed processed UIDs with current unread to avoid flooding on first start
    await this.seedProcessedUids();

    // Start polling
    this.pollTimer = setInterval(() => this.poll(), this.pollInterval);
  }

  private async seedProcessedUids(): Promise<void> {
    const client = this.getClient();
    try {
      await client.connect();
      const lock = await client.getMailboxLock('INBOX');
      try {
        const uids = await client.search({ seen: false }, { uid: true });
        for (const uid of uids) {
          this.processedUids.add(uid);
        }
        logger.info(
          { count: uids.length },
          'Seeded processed UIDs (existing unread)',
        );
      } finally {
        lock.release();
      }
    } catch (err) {
      logger.warn({ err }, 'Failed to seed processed UIDs');
    } finally {
      try { await client.logout(); } catch { /* ignore */ }
    }
  }

  private async poll(): Promise<void> {
    const client = this.getClient();
    try {
      await client.connect();
      const lock = await client.getMailboxLock('INBOX');

      try {
        const uids = await client.search({ seen: false }, { uid: true });
        const newUids = uids.filter((uid) => !this.processedUids.has(uid));

        if (newUids.length === 0) return;

        for (const uid of newUids) {
          this.processedUids.add(uid);

          try {
            const msg = await client.fetchOne(String(uid), {
              envelope: true,
              source: true,
              uid: true,
            });

            if (!msg?.envelope) continue;

            const env = msg.envelope;
            const fromAddr = env.from?.[0]?.address || '';
            const fromName = env.from?.[0]?.name || fromAddr;
            const subject = env.subject || '(no subject)';
            const date = env.date
              ? new Date(env.date).toISOString()
              : new Date().toISOString();

            // Check allow list — delete emails from non-allowed senders
            if (
              !this.allowFrom.includes('*') &&
              !this.allowFrom.includes(fromAddr.toLowerCase())
            ) {
              try {
                await client.messageDelete(String(uid), { uid: true });
                logger.info(
                  { from: fromAddr, uid },
                  'Deleted email from non-allowed sender',
                );
              } catch (delErr) {
                logger.warn({ from: fromAddr, uid, err: delErr }, 'Failed to delete non-allowed email');
              }
              continue;
            }

            // Parse body
            let bodyPreview = '';
            if (msg.source) {
              const { simpleParser } = await import('mailparser');
              const parsed = await simpleParser(msg.source);
              const text = parsed.text || '';
              bodyPreview = text.slice(0, 1000);
              if (text.length > 1000) bodyPreview += '...';
            }

            const content = `[Email from ${fromName} <${fromAddr}>]\nSubject: ${subject}\n\n${bodyPreview}`;

            // Deliver to targetJid (e.g., a Telegram group) or own JID
            const deliverJid = this.targetJid || `email:${this.imapUser}`;

            const group = this.opts.registeredGroups()[deliverJid];
            if (!group) {
              logger.debug(
                { deliverJid },
                'Email target JID not registered, skipping',
              );
              continue;
            }

            this.opts.onMessage(deliverJid, {
              id: `email-${uid}`,
              chat_jid: deliverJid,
              sender: fromAddr,
              sender_name: fromName,
              content,
              timestamp: date,
              is_from_me: false,
            });

            logger.info(
              { from: fromAddr, subject, uid },
              'Email received and delivered',
            );
          } catch (err) {
            logger.error({ uid, err }, 'Failed to process email');
          }
        }

        // Prune processed UIDs to prevent unbounded growth
        if (this.processedUids.size > 10_000) {
          const arr = [...this.processedUids];
          this.processedUids = new Set(arr.slice(-5000));
        }
      } finally {
        lock.release();
      }
    } catch (err) {
      logger.error({ err }, 'Email IMAP poll error');
    } finally {
      try { await client.logout(); } catch { /* ignore */ }
    }
  }

  async sendMessage(_jid: string, _text: string): Promise<void> {
    // Outbound email sending is handled by the agent's MCP tools, not the channel
  }

  isConnected(): boolean {
    return this.connected;
  }

  ownsJid(_jid: string): boolean {
    // This channel delivers to other channels (e.g., Telegram), doesn't own JIDs
    return false;
  }

  async disconnect(): Promise<void> {
    if (this.pollTimer) {
      clearInterval(this.pollTimer);
      this.pollTimer = null;
    }
    this.connected = false;
    logger.info('Email IMAP channel stopped');
  }
}

registerChannel('email-imap', (opts: ChannelOpts) => {
  const envVars = readEnvFile([
    'EMAIL_IMAP_HOST',
    'EMAIL_IMAP_PORT',
    'EMAIL_IMAP_USER',
    'EMAIL_IMAP_PASS',
    'EMAIL_POLL_INTERVAL',
    'EMAIL_ALLOW_FROM',
    'EMAIL_TARGET_JID',
  ]);

  const imapUser =
    process.env.EMAIL_IMAP_USER || envVars.EMAIL_IMAP_USER || '';
  const imapPass =
    process.env.EMAIL_IMAP_PASS || envVars.EMAIL_IMAP_PASS || '';

  if (!imapUser || !imapPass) {
    return null; // Silently skip if not configured
  }

  const allowFromStr =
    process.env.EMAIL_ALLOW_FROM || envVars.EMAIL_ALLOW_FROM || '*';

  return new EmailImapChannel(opts, {
    imapHost:
      process.env.EMAIL_IMAP_HOST || envVars.EMAIL_IMAP_HOST || 'imap.gmail.com',
    imapPort: parseInt(
      process.env.EMAIL_IMAP_PORT || envVars.EMAIL_IMAP_PORT || '993',
      10,
    ),
    imapUser,
    imapPass,
    pollInterval: parseInt(
      process.env.EMAIL_POLL_INTERVAL ||
        envVars.EMAIL_POLL_INTERVAL ||
        '30000',
      10,
    ),
    allowFrom: allowFromStr === '*'
      ? ['*']
      : allowFromStr.split(',').map((s) => s.trim().toLowerCase()),
    targetJid: process.env.EMAIL_TARGET_JID || envVars.EMAIL_TARGET_JID,
  });
});
