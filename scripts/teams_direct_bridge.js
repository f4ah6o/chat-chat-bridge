'use strict';

const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');

const restify = require('restify');
const {
  CloudAdapter,
  ConfigurationBotFrameworkAuthentication,
  MessageFactory,
  TeamsActivityHandler,
  TeamsInfo,
  TurnContext
} = require('botbuilder');

const STATE_KEY = 'teams_direct_bridge.state.v1';
const DEFAULT_SERVICE_URL = 'https://smba.trafficmanager.net/teams/';
const DEFAULT_OK_TAG = '#ok';
const DEFAULT_MAX_ATTACHMENT_BYTES = 10 * 1024 * 1024;

function nowIso () {
  return new Date().toISOString();
}

function escapeRegex (text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function safeString (value, fallback = '') {
  if (typeof value === 'string') return value;
  if (value == null) return fallback;
  return String(value);
}

function makeDirectUserKey (domainId, userId) {
  return `${domainId || 'default'}:${userId}`;
}

function normalizeFileName (name, fallback) {
  const base = safeString(name || fallback || 'attachment');
  return base.replace(/[^\w.\-() ]/g, '_').slice(0, 180);
}

function idsEqual (a, b) {
  return safeString(a).toLowerCase() === safeString(b).toLowerCase();
}

function delay (ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function createDefaultState () {
  return {
    version: 1,
    byDirectUserKey: {},
    byTeamsThreadConversationId: {},
    byTeamsRootActivityId: {}
  };
}

class BridgeStateStore {
  constructor (robot) {
    this.robot = robot;
  }

  load () {
    const state = this.robot.brain.get(STATE_KEY);
    if (state && typeof state === 'object') {
      if (!state.byDirectUserKey) state.byDirectUserKey = {};
      if (!state.byTeamsThreadConversationId) state.byTeamsThreadConversationId = {};
      if (!state.byTeamsRootActivityId) state.byTeamsRootActivityId = {};
      return state;
    }

    const fresh = createDefaultState();
    this.save(fresh);
    return fresh;
  }

  save (state) {
    this.robot.brain.set(STATE_KEY, state);
  }

  getByDirectUserKey (directUserKey) {
    return this.load().byDirectUserKey[directUserKey] || null;
  }

  getByTeamsThreadConversationId (threadConversationId) {
    const state = this.load();
    const directUserKey = state.byTeamsThreadConversationId[threadConversationId];
    if (!directUserKey) return null;
    return state.byDirectUserKey[directUserKey] || null;
  }

  getByTeamsRootActivityId (rootActivityId) {
    const state = this.load();
    const directUserKey = state.byTeamsRootActivityId[rootActivityId];
    if (!directUserKey) return null;
    return state.byDirectUserKey[directUserKey] || null;
  }

  putMapping (mapping) {
    const state = this.load();
    state.byDirectUserKey[mapping.directUserKey] = mapping;
    state.byTeamsThreadConversationId[mapping.teamsThreadConversationId] = mapping.directUserKey;
    state.byTeamsRootActivityId[mapping.teamsRootActivityId] = mapping.directUserKey;
    this.save(state);
  }

  touchMapping (mapping) {
    mapping.updatedAt = nowIso();
    this.putMapping(mapping);
  }
}

class TeamsInboundBot extends TeamsActivityHandler {
  constructor (bridgeService) {
    super();
    this.bridge = bridgeService;

    this.onMessage(async (context, next) => {
      this.bridge.observeTeamsContext(context.activity);
      await this.bridge.handleTeamsMessage(context);
      await next();
    });

    this.onConversationUpdate(async (context, next) => {
      this.bridge.observeTeamsContext(context.activity);
      await next();
    });
  }
}

class TeamsDirectBridge {
  constructor (robot) {
    this.robot = robot;
    this.stateStore = new BridgeStateStore(robot);
    this.threadCreateLocks = new Map();
    this.latestTeamsServiceUrl = null;
    this.latestTeamsTenantId = null;

    this.config = this.buildConfig();
    this.enabled = this.validateConfig();

    fs.mkdirSync(this.config.tmpDir, { recursive: true });
  }

  buildConfig () {
    return {
      microsoftAppId: process.env.MicrosoftAppId || '',
      microsoftAppPassword: process.env.MicrosoftAppPassword || '',
      teamsTeamId: process.env.TEAMS_TEAM_ID || '',
      teamsChannelId: process.env.TEAMS_CHANNEL_ID || '',
      teamsServiceUrl: process.env.TEAMS_SERVICE_URL || DEFAULT_SERVICE_URL,
      okTag: process.env.BRIDGE_OK_TAG || DEFAULT_OK_TAG,
      bridgePort: Number(process.env.BRIDGE_PORT || process.env.port || process.env.PORT || 3978),
      tmpDir: process.env.BRIDGE_TMP_DIR || path.join(os.tmpdir(), 'chat-chat-bridge'),
      attachmentMaxBytes: Number(process.env.BRIDGE_ATTACHMENT_MAX_BYTES || DEFAULT_MAX_ATTACHMENT_BYTES)
    };
  }

  validateConfig () {
    const missing = [];
    if (!this.config.microsoftAppId) missing.push('MicrosoftAppId');
    if (!this.config.microsoftAppPassword) missing.push('MicrosoftAppPassword');
    if (!this.config.teamsTeamId) missing.push('TEAMS_TEAM_ID');
    if (!this.config.teamsChannelId) missing.push('TEAMS_CHANNEL_ID');

    if (missing.length > 0) {
      this.robot.logger.error(`[bridge] disabled: missing required env vars: ${missing.join(', ')}`);
      return false;
    }
    return true;
  }

  start () {
    if (!this.enabled) return;

    const botFrameworkAuthentication = new ConfigurationBotFrameworkAuthentication(process.env);
    this.adapter = new CloudAdapter(botFrameworkAuthentication);
    this.adapter.onTurnError = async (context, error) => {
      this.robot.logger.error(`[bridge] teams onTurnError: ${error.stack || error}`);
      await context.sendTraceActivity('OnTurnError Trace', `${error}`, 'https://www.botframework.com/schemas/error', 'TurnError');
    };

    this.teamsBot = new TeamsInboundBot(this);
    this.startTeamsHttpServer();
  }

  startTeamsHttpServer () {
    this.server = restify.createServer();
    this.server.use(restify.plugins.bodyParser());

    this.server.post('/api/messages', async (req, res) => {
      try {
        await this.adapter.process(req, res, (context) => this.teamsBot.run(context));
      } catch (error) {
        this.robot.logger.error(`[bridge] failed to process /api/messages: ${error.stack || error}`);
      }
    });

    this.server.listen(this.config.bridgePort, () => {
      this.robot.logger.info(`[bridge] Teams endpoint listening on :${this.config.bridgePort}/api/messages`);
    });
  }

  observeTeamsContext (activity) {
    const serviceUrl = activity && activity.serviceUrl;
    if (serviceUrl) this.latestTeamsServiceUrl = serviceUrl;

    const tenantId = activity &&
      activity.channelData &&
      activity.channelData.tenant &&
      activity.channelData.tenant.id
      ? activity.channelData.tenant.id
      : activity && activity.conversation && activity.conversation.tenantId;

    if (tenantId) this.latestTeamsTenantId = tenantId;
  }

  getTeamsServiceUrl () {
    return this.latestTeamsServiceUrl || this.config.teamsServiceUrl;
  }

  getDirectBotUserId () {
    try {
      return this.robot.direct && this.robot.direct.api && this.robot.direct.api.dataStore && this.robot.direct.api.dataStore.me
        ? this.robot.direct.api.dataStore.me.id
        : null;
    } catch (error) {
      return null;
    }
  }

  isDirectPairTalkMessage (res) {
    return !!(res && res.message && res.message.roomType === 1);
  }

  isDirectBotSelfMessage (res) {
    const botUserId = this.getDirectBotUserId();
    const senderUserId = res && res.message && res.message.user && res.message.user.id;
    if (!botUserId || !senderUserId) return false;
    return idsEqual(botUserId, senderUserId);
  }

  extractDirectDomainId (message) {
    const room = message && message.room;
    const rooms = message && message.rooms;
    const roomObject = rooms && room ? rooms[room] : null;

    const candidates = [
      message && message.user && message.user.domainId,
      message && message.user && message.user.domain_id,
      message && message.domainId,
      roomObject && roomObject.domainId,
      roomObject && roomObject.domain && roomObject.domain.id
    ];

    const found = candidates.find((candidate) => candidate != null && candidate !== '');
    return found ? safeString(found) : 'default';
  }

  formatThreadRootText (meta, firstMessageText) {
    return [
      'Bridge thread created for direct pair-talk user.',
      `direct_user_id: ${meta.directUserId}`,
      `direct_user_name: ${meta.directDisplayName}`,
      `direct_room_id: ${meta.directRoomId}`,
      '',
      `[direct:${meta.directDisplayName}] ${firstMessageText}`
    ].join('\n');
  }

  formatDirectTextForTeams (meta, text) {
    return `[direct:${meta.directDisplayName} (${meta.directUserId})] ${text}`;
  }

  formatTeamsTextForDirect (teamsUserName, text) {
    return `[teams:${teamsUserName}] ${text}`;
  }

  async createTeamsThread (rootText) {
    const contextLike = {
      adapter: this.adapter,
      activity: {
        serviceUrl: this.getTeamsServiceUrl()
      }
    };

    const activity = MessageFactory.text(rootText);
    const [reference, rootActivityId] = await TeamsInfo.sendMessageToTeamsChannel(
      contextLike,
      activity,
      this.config.teamsChannelId,
      this.config.microsoftAppId
    );

    if (!reference || !reference.conversation || !reference.conversation.id) {
      throw new Error('thread creation returned empty conversation reference');
    }

    return {
      teamsThreadConversationId: reference.conversation.id,
      teamsRootActivityId: rootActivityId,
      teamsServiceUrl: reference.serviceUrl || this.getTeamsServiceUrl(),
      teamsTenantId: reference.conversation.tenantId || this.latestTeamsTenantId || null
    };
  }

  async ensureThreadForDirectUser (meta, firstMessageText) {
    const existing = this.stateStore.getByDirectUserKey(meta.directUserKey);
    if (existing) return { mapping: existing, created: false };

    if (this.threadCreateLocks.has(meta.directUserKey)) {
      return this.threadCreateLocks.get(meta.directUserKey);
    }

    const lock = (async () => {
      const thread = await this.createTeamsThread(this.formatThreadRootText(meta, firstMessageText));
      const mapping = {
        directUserKey: meta.directUserKey,
        directUserId: meta.directUserId,
        directDomainId: meta.directDomainId,
        directDisplayName: meta.directDisplayName,
        directRoomId: meta.directRoomId,
        teamsThreadConversationId: thread.teamsThreadConversationId,
        teamsRootActivityId: thread.teamsRootActivityId,
        teamsTeamId: this.config.teamsTeamId,
        teamsChannelId: this.config.teamsChannelId,
        teamsServiceUrl: thread.teamsServiceUrl,
        teamsTenantId: thread.teamsTenantId,
        createdAt: nowIso(),
        updatedAt: nowIso()
      };
      this.stateStore.putMapping(mapping);
      this.robot.logger.info(`[bridge] mapping created: ${meta.directUserKey} -> ${mapping.teamsThreadConversationId}`);
      return { mapping, created: true };
    })();

    this.threadCreateLocks.set(meta.directUserKey, lock);
    try {
      return await lock;
    } finally {
      this.threadCreateLocks.delete(meta.directUserKey);
    }
  }

  createTeamsConversationReference (mapping) {
    return {
      serviceUrl: mapping.teamsServiceUrl || this.getTeamsServiceUrl(),
      channelId: 'msteams',
      conversation: {
        id: mapping.teamsThreadConversationId,
        tenantId: mapping.teamsTenantId || this.latestTeamsTenantId || undefined
      },
      bot: {
        id: this.config.microsoftAppId
      }
    };
  }

  async continueTeamsConversation (mapping, callback) {
    const reference = this.createTeamsConversationReference(mapping);
    if (typeof this.adapter.continueConversationAsync === 'function') {
      await this.adapter.continueConversationAsync(this.config.microsoftAppId, reference, callback);
      return;
    }
    if (typeof this.adapter.continueConversation === 'function') {
      await this.adapter.continueConversation(reference, callback);
      return;
    }
    throw new Error('adapter does not support continueConversation');
  }

  async sendTextToTeamsThread (mapping, text) {
    await this.continueTeamsConversation(mapping, async (turnContext) => {
      await turnContext.sendActivity(MessageFactory.text(text));
    });
    this.stateStore.touchMapping(mapping);
  }

  async createUploadedAttachment (turnContext, localFilePath, fileName, contentType) {
    const fileData = fs.readFileSync(localFilePath);
    const connectorFactory = turnContext.turnState.get(turnContext.adapter.ConnectorFactoryKey);
    if (!connectorFactory) {
      throw new Error('connectorFactory not found in turn state');
    }

    const connector = await connectorFactory.create(turnContext.activity.serviceUrl);
    const conversationId = turnContext.activity.conversation.id;
    const response = await connector.conversations.uploadAttachment(conversationId, {
      name: fileName,
      originalBase64: fileData,
      type: contentType
    });

    const baseUri = connector.baseUri;
    const separator = baseUri.endsWith('/') ? '' : '/';
    const attachmentUri = `${baseUri}${separator}v3/attachments/${encodeURI(response.id)}/views/original`;
    return {
      name: fileName,
      contentType: contentType,
      contentUrl: attachmentUri
    };
  }

  async sendUploadedFileToTeamsThread (mapping, localFilePath, fileName, contentType, senderLabel) {
    await this.continueTeamsConversation(mapping, async (turnContext) => {
      const attachment = await this.createUploadedAttachment(
        turnContext,
        localFilePath,
        fileName,
        contentType || 'application/octet-stream'
      );
      await turnContext.sendActivity({
        type: 'message',
        text: `📎 ${senderLabel}: ${fileName}`,
        attachments: [attachment]
      });
    });
    this.stateStore.touchMapping(mapping);
  }

  async sendTextToDirect (mapping, text) {
    this.robot.send({ room: mapping.directRoomId }, { text });
    this.stateStore.touchMapping(mapping);
  }

  async sendFileToDirect (mapping, localFilePath, fileName, contentType, text) {
    this.robot.send(
      { room: mapping.directRoomId },
      {
        path: localFilePath,
        name: fileName,
        type: contentType || 'application/octet-stream',
        text: text || ''
      }
    );
    this.stateStore.touchMapping(mapping);
  }

  async handleDirectText (res) {
    if (!this.enabled) return;
    if (!this.isDirectPairTalkMessage(res)) return;
    if (this.isDirectBotSelfMessage(res)) return;

    const text = safeString(res && res.message && res.message.text).trim();
    if (!text) return;

    const user = res.message.user || {};
    const directUserId = safeString(user.id);
    if (!directUserId) return;

    const directDomainId = this.extractDirectDomainId(res.message);
    const directDisplayName = safeString(user.displayName || user.name || directUserId);
    const directRoomId = safeString(res.message.room);
    const directUserKey = makeDirectUserKey(directDomainId, directUserId);
    const meta = {
      directUserKey,
      directUserId,
      directDomainId,
      directDisplayName,
      directRoomId
    };

    try {
      const ensured = await this.ensureThreadForDirectUser(meta, text);
      if (!ensured.created) {
        await this.sendTextToTeamsThread(ensured.mapping, this.formatDirectTextForTeams(meta, text));
      }
    } catch (error) {
      this.robot.logger.error(`[bridge] direct->teams text failed for ${directUserKey}: ${error.stack || error}`);
    }
  }

  extractDirectFiles (res) {
    if (!res || !res.json) return [];
    if (Array.isArray(res.json.files)) return res.json.files;
    if (Array.isArray(res.json)) return res.json;
    if (typeof res.json === 'object' && (res.json.url || res.json.id)) return [res.json];
    return [];
  }

  async downloadDirectFileViaAdapter (res, remoteFile) {
    return new Promise((resolve, reject) => {
      let settled = false;
      const done = (a, b) => {
        if (settled) return;
        settled = true;

        if (a instanceof Error) return reject(a);
        if (b instanceof Error) return reject(b);

        const localPath = typeof a === 'string' ? a : (typeof b === 'string' ? b : null);
        if (!localPath) {
          return reject(new Error('direct adapter download callback returned no local path'));
        }
        resolve(localPath);
      };

      try {
        res.download(remoteFile, done);
      } catch (error) {
        reject(error);
      }
    });
  }

  async handleDirectFiles (res) {
    if (!this.enabled) return;
    if (!this.isDirectPairTalkMessage(res)) return;
    if (this.isDirectBotSelfMessage(res)) return;

    const files = this.extractDirectFiles(res);
    if (files.length === 0) return;

    const user = res.message.user || {};
    const directUserId = safeString(user.id);
    if (!directUserId) return;

    const directDomainId = this.extractDirectDomainId(res.message);
    const directDisplayName = safeString(user.displayName || user.name || directUserId);
    const directRoomId = safeString(res.message.room);
    const directUserKey = makeDirectUserKey(directDomainId, directUserId);
    const meta = {
      directUserKey,
      directUserId,
      directDomainId,
      directDisplayName,
      directRoomId
    };

    const firstSummary = `📎 [direct:${directDisplayName}] sent ${files.length} file(s).`;
    let mapping;
    try {
      const ensured = await this.ensureThreadForDirectUser(meta, firstSummary);
      mapping = ensured.mapping;
      if (!ensured.created) {
        await this.sendTextToTeamsThread(mapping, firstSummary);
      }
    } catch (error) {
      this.robot.logger.error(`[bridge] direct->teams file mapping failed for ${directUserKey}: ${error.stack || error}`);
      return;
    }

    for (const remoteFile of files) {
      const fileName = normalizeFileName(remoteFile && remoteFile.name, 'direct-file.bin');
      const contentType = safeString(remoteFile && (remoteFile.content_type || remoteFile.contentType), 'application/octet-stream');
      const sourceUrl = safeString(remoteFile && remoteFile.url);

      try {
        const localPath = await this.downloadDirectFileViaAdapter(res, remoteFile);
        const stat = fs.statSync(localPath);
        if (stat.size > this.config.attachmentMaxBytes) {
          throw new Error(`attachment exceeds max bytes (${stat.size} > ${this.config.attachmentMaxBytes})`);
        }

        await this.sendUploadedFileToTeamsThread(
          mapping,
          localPath,
          fileName,
          contentType,
          `direct:${directDisplayName}`
        );
      } catch (error) {
        const fallback = [
          `📎 [direct:${directDisplayName}] attachment upload failed; sent as link.`,
          `name: ${fileName}`,
          `url: ${sourceUrl || '(no url available)'}`,
          `error: ${safeString(error && error.message, 'unknown error')}`
        ].join('\n');
        this.robot.logger.warn(`[bridge] direct attachment fallback for ${directUserKey}: ${error.stack || error}`);
        await this.sendTextToTeamsThread(mapping, fallback);
      }
    }
  }

  isMessageMentioningBot (activity) {
    const mentions = TurnContext.getMentions(activity || {});
    const botId = activity && activity.recipient && activity.recipient.id;
    return mentions.some((mention) => mention && mention.mentioned && idsEqual(mention.mentioned.id, botId));
  }

  hasApprovalTag (text) {
    const regex = new RegExp(`${escapeRegex(this.config.okTag)}\\s*$`, 'i');
    return regex.test(safeString(text));
  }

  stripApprovalTag (text) {
    const regex = new RegExp(`${escapeRegex(this.config.okTag)}\\s*$`, 'i');
    return safeString(text).replace(regex, '');
  }

  getMappingForTeamsActivity (activity) {
    const conversationId = activity && activity.conversation && activity.conversation.id;
    if (conversationId) {
      const byThreadId = this.stateStore.getByTeamsThreadConversationId(conversationId);
      if (byThreadId) return byThreadId;
    }

    const replyToId = activity && activity.replyToId;
    if (replyToId) {
      const byRootId = this.stateStore.getByTeamsRootActivityId(replyToId);
      if (byRootId) return byRootId;
    }

    return null;
  }

  extractTeamsAttachmentInfo (attachment) {
    const content = attachment && attachment.content && typeof attachment.content === 'object'
      ? attachment.content
      : {};

    const downloadUrl = content.downloadUrl || attachment.contentUrl || null;
    return {
      fileName: normalizeFileName(attachment && attachment.name, 'teams-attachment.bin'),
      contentType: safeString(attachment && attachment.contentType, 'application/octet-stream'),
      downloadUrl: downloadUrl,
      displayUrl: safeString(downloadUrl || attachment.contentUrl)
    };
  }

  async downloadTeamsAttachmentToTmp (downloadUrl, fileName) {
    if (!downloadUrl) throw new Error('download URL is empty');
    if (typeof fetch !== 'function') throw new Error('global fetch is not available on this Node runtime');

    const response = await fetch(downloadUrl);
    if (!response.ok) {
      throw new Error(`attachment download failed: HTTP ${response.status}`);
    }

    const contentLength = Number(response.headers.get('content-length') || 0);
    if (contentLength > 0 && contentLength > this.config.attachmentMaxBytes) {
      throw new Error(`attachment exceeds max bytes (${contentLength} > ${this.config.attachmentMaxBytes})`);
    }

    const fileBuffer = Buffer.from(await response.arrayBuffer());
    if (fileBuffer.length > this.config.attachmentMaxBytes) {
      throw new Error(`attachment exceeds max bytes (${fileBuffer.length} > ${this.config.attachmentMaxBytes})`);
    }

    const unique = `${Date.now()}-${crypto.randomBytes(4).toString('hex')}`;
    const localFilePath = path.join(this.config.tmpDir, `${unique}-${fileName}`);
    fs.writeFileSync(localFilePath, fileBuffer);
    return localFilePath;
  }

  async handleTeamsMessage (context) {
    if (!this.enabled) return;

    const activity = context.activity || {};
    if (activity.type !== 'message') return;
    if (activity.conversation && activity.conversation.conversationType !== 'channel') return;
    if (!activity.replyToId) return;
    if (!this.isMessageMentioningBot(activity)) return;

    const rawText = safeString(activity.text);
    if (!this.hasApprovalTag(rawText)) return;

    const mapping = this.getMappingForTeamsActivity(activity);
    if (!mapping) {
      this.robot.logger.info(`[bridge] ignored teams message in unmanaged thread: conversation=${safeString(activity.conversation && activity.conversation.id)} replyTo=${safeString(activity.replyToId)}`);
      return;
    }

    let withoutMention = TurnContext.removeRecipientMention(activity) || safeString(activity.text);
    withoutMention = this.stripApprovalTag(withoutMention).trim();

    const teamsSenderName = safeString(activity.from && activity.from.name, safeString(activity.from && activity.from.id, 'unknown'));

    if (withoutMention) {
      try {
        await this.sendTextToDirect(mapping, this.formatTeamsTextForDirect(teamsSenderName, withoutMention));
      } catch (error) {
        this.robot.logger.error(`[bridge] teams->direct text failed for ${mapping.directUserKey}: ${error.stack || error}`);
      }
    }

    const attachments = Array.isArray(activity.attachments) ? activity.attachments : [];
    for (const attachment of attachments) {
      const info = this.extractTeamsAttachmentInfo(attachment);
      try {
        const localFilePath = await this.downloadTeamsAttachmentToTmp(info.downloadUrl, info.fileName);
        await this.sendFileToDirect(
          mapping,
          localFilePath,
          info.fileName,
          info.contentType,
          `[teams:${teamsSenderName}] attachment`
        );
        this.safeDeleteFileLater(localFilePath);
      } catch (error) {
        const fallback = [
          `[teams:${teamsSenderName}] attachment forward failed; sent as link.`,
          `name: ${info.fileName}`,
          `url: ${info.displayUrl || '(no url available)'}`,
          `error: ${safeString(error && error.message, 'unknown error')}`
        ].join('\n');
        this.robot.logger.warn(`[bridge] teams attachment fallback for ${mapping.directUserKey}: ${error.stack || error}`);
        await this.sendTextToDirect(mapping, fallback);
      }
    }
  }

  async safeDeleteFileLater (localFilePath) {
    try {
      await delay(5000);
      fs.unlink(localFilePath, () => {});
    } catch (_error) {
      // no-op
    }
  }
}

module.exports = (robot) => {
  const bridge = new TeamsDirectBridge(robot);
  bridge.start();

  robot.hear(/[\s\S]+/, async (res) => {
    await bridge.handleDirectText(res);
  });

  robot.hear('file', async (res) => {
    await bridge.handleDirectFiles(res);
  });

  robot.hear('files', async (res) => {
    await bridge.handleDirectFiles(res);
  });
};
