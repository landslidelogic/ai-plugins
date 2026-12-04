# Landslide Logic AI plugins

Claude plugins from [Landslide Logic](https://landslidelogic.com). This repo is a plugin
marketplace: add it once and Claude keeps the plugins up to date.

| Plugin      | What it does                                                                                                                                                       |
| ----------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `landslide` | The LL CRM connector with our house workflows (invoicing, call logs and prep, timesheets, week-ahead and month-end reviews), and branded Word and PDF exports of Claude Docs. |

## Install

### Claude (claude.ai, desktop and mobile apps)

1. Go to **Customize › Plugins** ([claude.ai/customize/plugins](https://claude.ai/customize/plugins)),
   choose **Add › Add marketplace** and enter `landslidelogic/ai-plugins`.
2. Install **landslide** and turn on **Sync automatically** so new versions arrive on their own.
3. In the plugin's **Connectors** tab, connect **ll-crm**: sign in with your
   @landslidelogic.com Microsoft account and click **Allow**.
4. For `doc-to-word`, turn on code execution and file creation (Settings › Capabilities).

### Claude Code

```
/plugin marketplace add landslidelogic/ai-plugins
/plugin install landslide@landslide-logic
```

Then turn on auto-update: `/plugin` › **Marketplaces** › `landslide-logic` › enable
auto-update (Claude Code leaves it off for marketplaces it doesn't ship with). Run `/mcp` and
sign in to **ll-crm**.

Plugins you turn on in Claude also load in Claude Code, so one install covers both.

## What's in `landslide`

| Skill         | Use it for                                                                            |
| ------------- | ------------------------------------------------------------------------------------- |
| `ll-crm`      | House rules for any CRM work (used automatically)                                     |
| `invoice`     | "Invoice Fabrikam for October": draft, Word/PDF, Outlook draft with the PDF, mark sent |
| `log-call`    | "Log this call": a note with decisions and to-dos, stage changes, contacts, time      |
| `prep-call`   | "Prep me for Northwind": a one-page brief before a call                               |
| `month-end`   | What to bill, what's overdue, drafts waiting                                          |
| `log-my-week` | Fill timesheet gaps from your client meetings                                         |
| `week-ahead`  | Monday brief: meetings with prep, to-dos, pipeline, money                             |
| `doc-to-word` | "Make this SOW a branded Word doc and PDF": cover page, brand styles, header, footer, and Claude Design proposal pages in front |

The CRM skills need an LL CRM account. `doc-to-word` works without one.

## Releasing a change

1. Change files under `plugins/landslide/`.
2. Bump `version` in `plugins/landslide/.claude-plugin/plugin.json` (CI fails without it).
   Claude only offers an update when the version changes.
3. Open a pull request; CI validates the marketplace and plugin and builds a test document.
   Merge to `main` and installs pick it up on their next sync.

See [CLAUDE.md](CLAUDE.md) for how the repo is laid out.
