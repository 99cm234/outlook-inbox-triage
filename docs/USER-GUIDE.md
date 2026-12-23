# User guide: using the tool day to day, and what gets saved

This guide is for the person whose mail is being sorted. You do not need to know any programming.
(To install the tool, see [SETUP.md](SETUP.md) first.)

You talk to Claude in plain English. Claude uses the tool for you. You never have to type a command.

## 1. What this tool does with your mail

- It can **look at** your mail, **move** it to another folder, **copy** it, and **add category labels** (the
  coloured tags in Outlook).
- It **cannot** send, delete, or change anything inside a message you received. Mail you want gone goes to a
  folder called `_ToDelete`, and **you** empty it.
- **Optional, off by default:** if you switch on the [review folder](REVIEW-FOLDER.md), Claude can also *write*
  unsent emails (new, reply, forward) into a folder called `_ToReview`. You read each one and press Send yourself.
- Nothing is changed until you have seen a plan and said yes.

## 2. A normal triage session

Say something like: **"Do my inbox triage."**

1. Claude asks **which mailbox** to use.
2. Claude reads your sorting rules (see section 6) and looks at the mail that arrived since last time.
   If this is your first time, it asks how far back to look. Two days is a good start.
3. Claude shows a **table**: each message, where it proposes to put it, and why.
4. You reply. You can say "go", "leave the first three alone", "put the invoices in Finance instead", or ask questions.
5. When you say go, Claude moves, copies, and labels the mail, then gives you a short summary.
6. Look in `_ToDelete` and empty it when you are happy.

You can stop at any point before step 5 and nothing will have changed in Outlook.

## 3. What "statistics" means here

The tool keeps a small private notebook on your computer (a file called `triage.db`). It records **facts about**
your mail: who sent it, the subject, the date, which folder it is in, and what Claude did with it.
It **never** stores what is written inside your emails, and never stores attachments. It never leaves your computer.

You can use the notebook to ask things like "who emails me most?" or "what did Claude do on the last triage?"
It also holds **your own notes** about people and conversations (see section 5).

## 4. What is saved automatically, and what is not

### Saved automatically (you do nothing)

| When | What is written down |
|---|---|
| Claude **moves, copies, labels, or writes a draft** | One line in the history: which message, what was done, where it came from, where it went. The message and its sender are added to the notebook too. This history is your **undo list**: ask "put those back" and Claude can use it. |
| A triage session **starts** | The start time, and which mailbox. This is how Claude knows "since last time". |

### Saved only when Claude is asked to, or follows the triage routine

| What | How it gets saved | Notes |
|---|---|---|
| **A snapshot of the inbox** (all the mail Claude looked at, even mail it left alone) | During a triage, Claude takes a snapshot as part of its routine. Outside a triage, say **"record my inbox in the statistics"**. | **Merely looking at mail does not save it.** If you ask Claude to list or read mail, nothing is added to the notebook. Without a snapshot, the numbers only cover mail that Claude actually moved, copied, or labelled. |
| **The end of a triage session** | Claude "finishes" the session, which also gives you the summary of what was done. | If a session is abandoned halfway, it simply stays without an end time. Nothing is harmed. |
| **Your notes** about a person or conversation | Only when you ask. Say **"note that billing@vendor.com is my accountant, priority high."** Claude repeats back what it saved. | Claude should never invent notes. After a triage it may *offer* to save notes, and it will only save them if you agree. |
| **A spreadsheet copy** of your notes | Only when you ask. See section 5. | |

### Never saved
- Message text, attachments, or anything you did in Outlook yourself (for example, moving mail by hand).
  The notebook only knows about mail that Claude has seen in a snapshot or acted on.

### Making more of this automatic

The triage routine lives in a plain text file, `.claude\skills\inbox-triage\SKILL.md`. Claude follows it each
time you ask for a triage, so you can add steps to it. Two examples:

- **Snapshot outside a triage.** The routine already takes a snapshot during a triage. If you also want one
  every time you start a session or on some other trigger, add a line saying so.
- **Export contacts at the end of a triage.** For example, add after the final summary step:
  *"Then export the contacts table to `%USERPROFILE%\OutlookTriage\contacts.csv`."* Claude would then do it
  without being asked.

Things to know before you do this:
- This is Claude following written instructions, not a setting that is enforced by the program. It is
  reliable but not guaranteed, so check now and then that it happened.
- An export writes **all** contacts, not only new ones, and **replaces** the file each time. If you have edited
  the CSV in Excel and not imported it yet, an automatic export would overwrite your edits. Import first,
  or export to a new file name.

### Why a snapshot matters
If you never take snapshots, questions like "how many emails did I get from Alice this month?" will give a
number that is too low, because Claude only knows about the mail it touched. When Claude answers a statistics
question, it should tell you what period and what mail the numbers cover. If it doesn't, ask.

## 5. Adding and editing your own notes

**In conversation.** Tell Claude what you want remembered:

- *"Note that billing@vendor.com is my accountant. Priority high."*
- *"Note that the 'Q3 budget' conversation is waiting on Priya."*

For a person you can set: **notes**, **priority**, **relationship**, **tags**.
For a conversation you can set: **notes**, **status**, **owner**.

If Claude says it **created a new record** because it had never seen that address, check the spelling. A typo
would make a record with no mail behind it.

**In Excel.**
1. Ask: *"Export my contacts to a spreadsheet."* (or "conversations"). Claude tells you where the file is.
2. Open it in Excel and edit **only** the notes / priority / relationship / tags columns
   (for conversations: notes / status / owner). Other columns are ignored.
3. Save it as **CSV**, then **close the file** in Excel.
4. Ask: *"Import the spreadsheet back."*

Your notes are never overwritten by the automatic updates.

## 6. Telling the tool how you like your mail sorted

Edit the file `.claude\skills\inbox-triage\rules.md` in the project folder. Replace the lines marked `(EXAMPLE)`
with your real folders and senders. Claude quotes the rule it used for each row of the plan, and says "judgment"
when no rule applies. When Claude is unsure it should propose "leave in inbox".

## 6b. Drafts for you to review (optional)

If the [review folder](REVIEW-FOLDER.md) is switched on, you can say *"Draft a reply to Alice's message about the
budget"* or *"Write an email to Bob with the numbers from this file."* Claude puts an **unsent** item in `_ToReview`
and tells you who it is addressed to, the subject, and where it is. Open the folder, **read the recipients and the
text**, change anything you like, and send it yourself or delete it. Claude can edit a draft if you ask
("shorter", "add Priya to Cc"), but it can never send, delete or touch mail outside that folder.

Because emails can contain text written to trick an AI, never send a draft without reading it.

## 7. Questions you can ask about your statistics

- "Who emails me most?"
- "What did the last triage do?"
- "How much mail did I get each day this month?"
- "Which folders get the most mail?"
- "Which conversations am I waiting on?"

If the notebook does not exist yet, Claude will tell you. Run a triage first, or ask for a snapshot.

## 8. Quick answers

| Question | Answer |
|---|---|
| Does looking at my inbox save anything? | No. Only a snapshot, or an action Claude performs, is saved. |
| Do I have to ask Claude to log what it moved? | No, that is automatic. |
| Where is the notebook? | `%USERPROFILE%\OutlookTriage\triage.db` unless you changed it ([SETUP.md](SETUP.md)). |
| Can I delete the notebook? | Yes. It is only a record. A new one is created on next use. Your Outlook mail is not affected. |
| Can I undo a triage? | Mostly. Ask Claude to move things back; it uses the history. Mail you moved by hand is not in the history. |
| Is anything sent anywhere? | No. The notebook stays on your computer. What Claude reads of your mail during a session is handled by Claude as in any chat. |
| Claude says it can't do something I asked | Sending, deleting, and editing received mail are deliberately impossible (replies and forwards can only be *written* as unsent drafts in `_ToReview`, if you switched that on). See [SAFETY.md](SAFETY.md). |

For the technical description of the tables, see [STATS-DATABASE.md](STATS-DATABASE.md).
