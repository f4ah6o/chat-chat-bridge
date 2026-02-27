# chat-chat-bridge

Bridge between:

- direct4b daab bot DM (pair-talk only)
- Microsoft Teams fixed team/channel threads (one thread per direct user id)

## Behavior

- `direct -> Teams`
  - listens only to pair-talk (`roomType === 1`)
  - creates one Teams thread per direct user id (persisted via Redis brain)
  - forwards text as replies in that thread
  - forwards attachments; if upload fails, falls back to link text
- `Teams -> direct`
  - only for channel replies where:
    - bot is mentioned
    - message ends with `#ok` (case-insensitive)
  - ignores unmanaged threads
  - forwards text and attachments

## Requirements

- Node.js `>=18 <25` (22 LTS recommended)
- Redis (for `lisb-hubot-redis-brain`)
- direct bot token (`HUBOT_DIRECT_TOKEN`)
- Teams bot app registration and app installed in the target team/channel

## Setup

1. Install deps:

```bash
bin/node_lts "$(command -v npm)" install
```

2. Create `.env` from sample:

```bash
cp .env.example .env
```

3. Fill required env vars:

- `HUBOT_DIRECT_TOKEN`
- `MicrosoftAppId`
- `MicrosoftAppPassword`
- `TEAMS_TEAM_ID`
- `TEAMS_CHANNEL_ID`

4. Run:

```bash
npm start
```

Teams endpoint:

- `POST /api/messages` on `BRIDGE_PORT` (default `3978`)

## Notes

- `hubot-direct` transitively depends on `libxmljs` and does not work on Node 25.
- `bin/node_lts` auto-switches to `node@22` via `npx` when system Node is 25+.
- mapping state key: `teams_direct_bridge.state.v1` (Hubot brain private storage)
- external scripts: `lisb-hubot-redis-brain`
