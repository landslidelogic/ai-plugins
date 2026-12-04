# CLAUDE.md

Landslide Logic's public Claude plugin marketplace (`landslide-logic`), installed with
`/plugin marketplace add landslidelogic/ai-plugins` or Customize › Plugins › Add marketplace.

## Layout

```
.claude-plugin/marketplace.json     the catalog: marketplace name "landslide-logic", lists plugins/
plugins/landslide/                  the one plugin
  .claude-plugin/plugin.json        name, version (bump on every change), metadata
  .mcp.json                         the ll-crm connector (remote, OAuth via Microsoft)
  skills/<skill>/SKILL.md           one folder per skill; doc-to-word also has scripts/ and assets/
tests/                              test_doc_to_word.py + fixtures/sample.docx (made-up content)
.github/workflows/validate.yml      plugin validation, version-bump check, the doc-to-word test
```

## Rules

- **Public repo.** No client names, real people other than Landslide staff in their own
  roles, credentials or internal URLs beyond the CRM's public address. Examples use made-up
  companies (Northwind, Contoso, Fabrikam) and people (Jordan Lee).
- **Bump `version`** in `plugins/landslide/.claude-plugin/plugin.json` with every change under
  `plugins/landslide/`; installs only update when it changes. CI enforces this.
- **Skill frontmatter**: `name` matches the folder; no `<...>` anywhere in it (claude.ai's
  plugin upload rejects tag-like text).
- **Scripts run in claude.ai's sandbox too**: Python 3 standard library only, paths relative
  to the skill folder, outputs written where the skill says.
- The CRM's MCP tools live in the CRM's own repo; skills here describe how to use them. When a
  tool is renamed or added there, update the skills here in the same release.

## Checks

```bash
claude plugin validate --strict .
claude plugin validate --strict plugins/landslide
python3 tests/test_doc_to_word.py
```
