# Manual tests with a real Outlook Classic

The unit tests use a made-up Outlook. These need the real one, on a computer with Outlook Classic (OUTLOOK.EXE)
installed and signed in. Before starting, note the unread count of two folders and the number of items in Sent Items,
Deleted Items and Drafts: at the end, none of them may have changed.

## Outlook closed

1. Close Outlook. Ask Claude "who am I signed in as in Outlook?" (`outlook_whoami`).
   Expect: *Outlook Classic is not running; open it and try again*. Outlook does **not** start.
2. Start only New Outlook, if installed. Same question. Expect: New Outlook can't be read.

## Outlook open

3. Open Outlook Classic. `outlook_whoami`: your name, your accounts, the limits, `read_only: true`.
4. `outlook_list_folders`: your folders by path; with `OUTLOOK_READER_FOLDERS=Inbox` set, only the Inbox and its
   subfolders, and no calendar.
5. `outlook_list_mails` on the Inbox, 7 days: the newest messages; the view lists them. Unread counts unchanged.
6. `outlook_search_mails` for a word you know is in a recent subject: found. Try `' OR 1=1` as the words: no error
   from Outlook, nothing odd found.
7. `outlook_get_mail` on an **unread** message: its body between the UNTRUSTED markers. In Outlook it is **still
   unread**. Open it in the view too: still unread.
8. A message with an HTML body and a signature: text only, no hidden text, no link opened.
9. `outlook_list_events` for 14 days, with a recurring meeting in your calendar: each occurrence listed; at most 50.
   Ask for 365 days: it ends, at most 50 meetings.
10. `outlook_get_event` on one meeting: attendees and notes. On the third occurrence of a recurring meeting (Details
    in the calendar view): that occurrence's date, not the series' first.
11. With `OUTLOOK_READER_MAX_DAYS=30`: `outlook_get_mail` on a message older than 30 days (its entry_id from an
    earlier list) is refused.

## Outlook closing while in use

12. Ask for a list, then close Outlook, then ask again: *not running*, no crash; open Outlook, ask again: it works.
13. With `OUTLOOK_READER_EXIT_WITH_OUTLOOK=1`: close Outlook; the server ends within about 10 seconds.

## Outlook's security question

14. If Outlook asks "A program is trying to access e-mail address information": the call answers after 60 seconds
    that Outlook didn't answer. Allowing it in Outlook lets the next call through.

## Audit log and footprint

15. `%LOCALAPPDATA%\outlook-classic-reader\audit.log` has one line per call above, with no subject, body or address.
16. `netstat -ano` while the server runs: no listening port and no connection from its process.

## Project Analyzer

17. On the plug-in's page **Outlook's folders**: your folders. **Check the Outlook reader**: Outlook open and signed.
18. Match one folder to a test job (Read a job > Match an Outlook folder to this job), then **Read this job's Outlook
    folders**: its messages added with attachments; a second read adds nothing new.
19. Move a new message into that folder in Outlook, read again: only that one is added. Then move in a message that
    arrived **last month**, read again: it is added too (what's new is by Message-ID, not by date).
19a. A folder with an undeliverable report or a meeting request in it reads through, the report left out.

## At the end

20. The unread counts of step 0, and Sent Items, Deleted Items and Drafts, are as they were. Nothing new was sent.
