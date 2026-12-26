# PA Approval Admin Tool for Power Platform ToolBox

See every Power Automate approval in an environment, who it is waiting on, and remind the people holding it up.

This is the [Power Platform ToolBox](https://www.powerplatformtoolbox.com) (PPTB) version of the
[XrmToolBox plugin](https://github.com/tony-dai-meng/ApprovalAdministrationTool).

![The tool with sample data](docs/main.jpg)

> **Early version.** It has been tested with made-up data only, not yet inside PPTB or against a live environment.

## What works

| | XrmToolBox | PPTB |
| --- | --- | --- |
| List, search, sort and filter approvals; edit the query | Yes | Yes |
| See who an approval is with, its steps, answers and details | Yes | Yes |
| Remind approvers | Outlook draft | Draft in Outlook on the web |
| Let an AI assistant list the open approvals | No | Yes (read-only) |
| Approve, reject, respond, reassign, cancel | Yes | **Not yet** |

Those last actions need a Microsoft Teams sign-in, which PPTB cannot give tools yet, so their buttons are switched off.
The code for them is here and tested against a fake Teams. Before they are switched on, the XrmToolBox version's crash
recovery must be ported too: it gives approvals back to their owners if the tool closes halfway.

## What this tool changes

Nothing in Dataverse. It only reads:

- approvals, their requests and their responses
- users (name, job title, email address, photo)
- your own security roles, to check that you are a System Administrator

**Remind** opens an email draft in your browser for each approver you pick. Nothing is sent until you press Send.

In PPTB it saves your query, your reminder wording and whether column headers show logical names. **Reset settings** puts
them back.

## Privacy

There is no telemetry, and the tool has no server. Two things can leave your computer:

- **Remind** puts the approver's address, the subject and the message in an `outlook.office.com` link.
- Images in an approval's details are loaded from wherever they are hosted.

If you turn on AI access (below), the assistant you connect receives approval titles, people's names, dates, types and
statuses. It does not receive approval details or email addresses.

## Using it with an AI assistant

PPTB 1.2.8 has an experimental MCP server, off by default. Once it is on in PPTB's settings and your assistant is
connected to it, you can ask things like "which approvals have been waiting on Sam for over a week?"

| Input | Meaning |
| --- | --- |
| `openForDays` | Only approvals created at least this many days ago |
| `person` | Only approvals waiting on someone whose name contains this |
| `top` | How many to list, oldest first (1 to 200; default 50) |

It can only read. Approval titles are written by other people, so a title could try to give the assistant instructions.
The tool tells the assistant to treat them as data, but be careful which other tools you let it use at the same time.

## Building it

Needs Node.js 22 or later.

```powershell
npm install
npm run build
```

To try it in PPTB: **Settings → Show Debug Menu**, then **Debug → Load Local Tool**, and pick this folder.

| Command | What it does |
| --- | --- |
| `npm run dev` | Runs it in a browser with made-up data. Add `?teams` to the address to try every button, `?dark` or `?notadmin` |
| `npm test` | Runs the tests |
| `npm run validate` | Checks the package against PPTB's rules |

## AI assistance

This tool was written with the help of Claude (Anthropic).

## License

[MIT](LICENSE.txt). The PPTB agent skills in `.claude/skills` come from
[pptb-agent-skills](https://github.com/PowerPlatformToolBox/pptb-agent-skills) and keep their own
[GPL-3.0 license](.claude/skills/LICENSE). They are not part of the built tool.
