# PA Approval Admin Tool for Power Platform ToolBox

See, approve, reject, reassign, cancel and chase every Power Automate approval in an environment.

This is the [Power Platform ToolBox](https://www.powerplatformtoolbox.com) (PPTB) version of the
[XrmToolBox plugin](https://github.com/tony-dai-meng/ApprovalAdministrationTool).

![The tool with sample data](https://raw.githubusercontent.com/tony-dai-meng/ApprovalAdministrationTool_PPBT/master/docs/main.jpg)

> **Early version.** It has been tested with made-up data only, not yet against a live environment. Try each action on an
> approval that does not matter first.

## What it does

- Lists, searches, sorts and filters approvals, and lets you edit the query (Ctrl+Z and Ctrl+Y work there).
- Shows who an approval is with, its steps, answers and details, in a flow chart. Hover over a speech bubble to read the
  comment someone left with their response. If an approval was reassigned, everyone who had it is stacked in that step, with
  arrows down to whoever has it now.
- **Approve**, **Reject** or **Action** (custom responses) on behalf of an approver, **Reassign**, and **Cancel**: one approval
  or every ticked one. Each is checked before anything changes, and failed ones can be tried again.
- **Remind** emails approvers from your mailbox, or opens drafts in Outlook on the web for you to send.
- Picks up after itself if it is closed halfway: see [If it closes in the middle](#if-it-closes-in-the-middle).
- Lets an AI assistant list the open approvals (read-only).

You must be a System Administrator in the environment to use the actions.

## Signing in to Microsoft

Your PPTB connection only works for Dataverse, so the first action you use asks for one more sign-in: copy the code it
shows, open Microsoft's page, and enter it with your own account. PPTB also asks once to let the tool reach three Microsoft
sites. Opening drafts needs neither.

- The tool never sees your password. The sign-in is kept in memory only and forgotten when you close the tool.
- It signs in as Microsoft's own Teams app and uses the Approvals service Teams uses. **Neither is a documented, supported
  way in**, so Microsoft or your tenant can block them.
- If Entra ID refuses the Teams app, the tool asks for the client ID of your own app registration. It needs "Allow public
  client flows" set to Yes, the Approvals API's delegated permission, and Microsoft Graph's `Mail.Send` and
  `User.ReadBasic.All` for reminders.
- If your organisation blocks signing in with a code (many do), the actions will not work; your own app registration does
  not get round that.

## What this tool changes

Only when you confirm an action:

| Action | Changes |
| --- | --- |
| Approve, Reject, Action | Answers the request. **The answer is recorded as yours**, not the approver's |
| Reassign | Gives the request to someone else. Switches on "allow reassignment" for the approval if it is off |
| Cancel | Cancels the approval. Switches on "allow cancel" if it is off, and attaches your comment as a note |
| Remind | Sends email from your mailbox, kept in Sent Items. Nothing in Dataverse |

Teams only lets a row's owner act on it, so for a moment the tool assigns the request (or, to cancel, the approval) to you,
then gives it back. If the action fails, it undoes what it changed.

### If it closes in the middle

Before it takes over a row or starts on several approvals, the tool writes down what it is doing. Next time you connect to
that environment, it offers to give back any row left with you, then to finish the rest. Each approval is checked again
first. A reminder that may already have been sent is not sent twice.

### What it saves in PPTB

Your query, reminder wording, column heading choice and app registration's client ID; **Reset settings** clears these. While
an action runs, also the titles, names and comment needed to finish it later. PPTB keeps tools' settings as plain text.

## Privacy

There is no telemetry, and the tool has no server. Besides Dataverse, it talks to:

- `login.microsoftonline.com`, to sign you in
- `approvals.teams.microsoft.com`, to carry out the action: the approval's ID, your comment, and the new approver's address
- `graph.microsoft.com`, to send reminders, and to show profile photos once you have signed in
- `outlook.office.com`, only if you open a reminder as a draft: the address, subject and message are in the link
- wherever the images in an approval's details are hosted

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
| `npm run dev` | Runs it in a browser with made-up data. Add `?signedin`, `?blocked`, `?leftover`, `?dark` or `?notadmin` to the address to see those cases |
| `npm test` | Runs the tests |
| `npm run validate` | Checks the package against PPTB's rules |

## Credits

A port of the [PA Approval Admin Tool for XrmToolBox](https://github.com/tony-dai-meng/ApprovalAdministrationTool) by
[Tony Dai](https://github.com/tony-dai-meng), who also makes this version.

## AI assistance

This tool was written with the help of Claude (Anthropic).

## License

[MIT](https://github.com/tony-dai-meng/ApprovalAdministrationTool_PPBT/blob/master/LICENSE.txt). The PPTB agent skills in `.claude/skills` come from
[pptb-agent-skills](https://github.com/PowerPlatformToolBox/pptb-agent-skills) and keep their own
[GPL-3.0 license](https://github.com/tony-dai-meng/ApprovalAdministrationTool_PPBT/blob/master/.claude/skills/LICENSE). They are not part of the built tool.
