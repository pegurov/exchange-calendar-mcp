# exchange-calendar-mcp

MCP server that connects your corporate **on-premise Microsoft Exchange** calendar to Claude Code / Claude Desktop. Search common free slots, create / cancel meetings (including recurring series), respond to invites, resolve colleagues by name — all from the chat.

Built on top of [`exchangelib`](https://github.com/ecederstrand/exchangelib). Talks to EWS directly, supports self-signed SSL, no admin privileges required.

## Prerequisites

- macOS (credentials are read from Keychain; other OSes need the credentials code adapted)
- Python 3.11+
- [`uv`](https://docs.astral.sh/uv/) (`brew install uv`)
- Network access to your corporate Exchange server (VPN / office network)
- Your Exchange mailbox + password

## Setup

### 1. Clone

```bash
git clone https://github.com/pegurov/exchange-calendar-mcp.git
cd exchange-calendar-mcp
uv sync
```

### 2. Store your Exchange password in Keychain

```bash
security add-generic-password \
  -s exchange-calendar-mcp \
  -a you@example.com \
  -w '<your-password>'
```

The server reads the password via `security find-generic-password -s exchange-calendar-mcp -a <EXCHANGE_EMAIL> -w`.

### 3. Register the MCP with your client

Add to `~/.claude.json` (Claude Code) or `~/Library/Application Support/Claude/claude_desktop_config.json` (Claude Desktop):

```json
{
  "mcpServers": {
    "exchange-calendar": {
      "command": "uv",
      "args": ["--directory", "/absolute/path/to/exchange-calendar-mcp", "run", "python", "server.py"],
      "env": {
        "EXCHANGE_SERVER": "mail.example.com",
        "EXCHANGE_EMAIL": "you@example.com",
        "EXCHANGE_NO_VERIFY_SSL": "1"
      }
    }
  }
}
```

Reconnect (`/mcp` in Claude Code, or restart the client). 19 `exchange-calendar__*` tools should appear.

### 4. Environment variables

| Var | Required | Meaning |
|---|---|---|
| `EXCHANGE_SERVER` | yes | Your Exchange host (e.g. `mail.example.com`) |
| `EXCHANGE_EMAIL` | yes | Your corporate email |
| `EXCHANGE_NO_VERIFY_SSL` | de-facto yes on-prem | `1` — skip SSL verification (for self-signed certs) |
| `EXCHANGE_USERNAME` | no | Defaults to `EXCHANGE_EMAIL` |

Local timezone is read from `/etc/localtime` automatically.

## Tools

### Calendar
| Tool | Purpose |
|---|---|
| `list_events` | Events for a date / date range |
| `get_event` | Full event details (body included) |
| `list_events_week` | Current work week (Mon–Fri) |
| `tomorrow_agenda` | Tomorrow's agenda |
| `search_events` | Search by subject |

### Free/Busy
| Tool | Purpose |
|---|---|
| `free_busy` | Free/busy view of your own calendar |
| `check_availability` | Free/busy for a list of emails |
| `find_free_slots` | Common free windows for a group. `include_tentative=False` by default — Tentative slots stay available |

### Create / Modify
| Tool | Purpose |
|---|---|
| `create_event` | Create a meeting, optionally a recurring series (weekly/daily, end date or count) |
| `update_event` | Update fields; can convert a single event into a series |
| `cancel_event` | Cancel as organiser; `message` is written into the body before cancellation |
| `delete_event` | Move to Trash |
| `forward_event` | Forward an invite |

### Respond
| Tool | Purpose |
|---|---|
| `accept_event` | Accept |
| `decline_event` | Decline |
| `tentatively_accept_event` | Tentative |
| `propose_new_time` | Propose a new time |

### People
| Tool | Purpose |
|---|---|
| `resolve_names` | Look up a colleague's email via Exchange GAL by partial name or login |
| `search_contacts` | Search your personal Contacts folder |

## Recipes

- "What's on my calendar tomorrow?"
- "Find a 30-minute slot next week with alice and bob"
- "Book a weekly 1:1 with carol on Wednesdays 15:00 until end of Q2"
- "Cancel my 2pm meeting on 25 April with message: rescheduling to next week"
- "Propose a new time for meeting X, one hour later"

The agent will chain `resolve_names` → `find_free_slots` → `create_event` as needed.

## Troubleshooting

**`ssl.SSLCertVerificationError`** — set `EXCHANGE_NO_VERIFY_SSL=1`.

**`EXCHANGE_SERVER env var is required` / `EXCHANGE_EMAIL env var is required`** — missing env in the MCP client config.

**`security: SecKeychainSearchCopyNext: The specified item could not be found in the keychain.`** — Keychain entry not created. Re-run step 2. Verify with:
```bash
security find-generic-password -s exchange-calendar-mcp -a you@example.com -w
```

**`ErrorConnectionFailed` / timeouts** — no route to the Exchange host, check VPN.

**`'NoneType' object has no attribute 'api_version'` on `resolve_names`** — should be fixed (protocol is warmed up via `account.root`). File an issue if you still see it.

## Limitations

- No per-occurrence edits of recurring series — only the master series. Cancel one specific occurrence from Outlook for now.
- No delegated access (someone else's calendar) — only your own mailbox.
- Requires network access to your Exchange server at MCP startup.
- `search_contacts` reads up to 500 personal contacts — for larger corporate directories use `resolve_names` (backed by GAL, unbounded).

## Contributing

Issues and PRs welcome. The code is intentionally one `server.py` file — easy to audit, fork, extend.

## License

MIT (add a `LICENSE` file in your fork if you want to be explicit).
