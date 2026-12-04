# landslide

Landslide Logic in Claude: the LL CRM connector (https://crm.landslidelogic.com) with our
house workflows, and branded Word and PDF exports of Claude Docs.

Install from the `landslide-logic` marketplace (https://github.com/landslidelogic/ai-plugins):

```
/plugin install landslide --marketplace landslidelogic/ai-plugins
```

In Claude (web, desktop, mobile): **Customize › Plugins › Add › Add marketplace**, enter
`landslidelogic/ai-plugins`, install **landslide**, turn on **Sync automatically**, then
connect **ll-crm** in the plugin's Connectors tab.

| Skill         | Use it for                                                                            |
| ------------- | ------------------------------------------------------------------------------------- |
| `ll-crm`      | House rules for any CRM work (used automatically)                                     |
| `invoice`     | "Invoice Fabrikam for October": draft, Word/PDF, Outlook draft with the PDF, mark sent |
| `log-call`    | "Log this call": a note with decisions and to-dos, stage changes, contacts, time      |
| `prep-call`   | "Prep me for Northwind": a one-page brief before a call                               |
| `month-end`   | What to bill, what's overdue, drafts waiting                                          |
| `log-my-week` | Fill timesheet gaps from your client meetings                                         |
| `week-ahead`  | Monday brief: meetings with prep, to-dos, pipeline, money                             |
| `doc-to-word` | A Claude Doc or .docx as a branded Word file and PDF with a cover page                |

**Scheduled tasks:** the CRM skills work on a Claude schedule (e.g. `week-ahead` every Monday,
`month-end` on the 1st, `log-my-week` on Fridays). Unattended, Claude changes nothing in the
CRM and sends no email: it leaves a report, Outlook drafts at most, and a "Ready for you to
approve" list you can say back to it.

Claude acts as you, with your CRM permissions. It can record a payment on a sent invoice, but
can't delete anything. Disconnect any time in the CRM: Settings › Connected apps.

**doc-to-word** needs Python 3 (and LibreOffice for the PDF; without it you get the Word file
and save it as PDF from Word). In claude.ai, export the doc with **Export › Word** and attach
it; in Claude Code it exports the doc itself. The fonts (Crimson Pro, Public Sans) are bundled
under the SIL Open Font License.
