<!-- Copy of the design Carter approved on 2026-12-25 (https://claude.ai/artifact/Md7QN4uZqLVGAEzt15GKum), taken that day. -->

> **Since 2026-12-28** the macros run in Outlook, not in an Excel workbook: see [the move](2026-12-28-outlook-move.md). Code in Outlook is trusted by Outlook, so the question of Excel driving Outlook and the fallback to the TemplateMerge window no longer arise.

# Amicus system: attorney sheets and generated emails

## Summary

The Contact Book will write two kinds of sheet from a case’s list, read either one back, and generate the draft emails itself. The **attorney sheet** is your formatted layout with sub-headers. The **email sheet** is the standard workbook that TemplateMerge reads.

- **Direct route:** build the list, choose a template, generate the emails.
- **With attorney review:** build the list, write the attorney sheet, bring back their edited copy, approve the changes, then generate the emails.

To turn an email sheet into an attorney sheet, or the reverse, you pick the file and get the other one. Nothing is ever sent, and none of this is built until the current version works on your work PC.

```mermaid
flowchart LR
  A[Attorney sheet] -- goes to --> L[Attorneys]
  L -- edited copy --> A
  C[(The case's list, in the Contact Book)] -- write --> A
  A -- bring back --> C
  C -- write --> E[Email sheet]
  E -- read back --> C
  T[Your template] --> D[Draft emails, never sent]
  E -- generate --> D
```

The direct route is the middle and right of the picture. Attorney review is the loop on the left, and it can run at any point, including after the email sheet has been tailored.

## What changes from the current version

The current Contact Book already writes an email sheet and a grouped case sheet, but it assumes nobody reviews them. These parts would go wrong with attorneys in the loop:

| Now | Problem | New behavior |
| --- | --- | --- |
| Export marks every picked organization *Contacted* | Untrue while attorneys are still deciding, and it ends up in the outreach history | Progress is *Listed*, then *Drafted* when emails are generated, then *Contacted* when you press **Mark as sent** |
| A row missing from a re-imported sheet changes nothing | An organization an attorney deleted would still get an email | The sheet is compared with the copy that went out, so a deletion counts |
| The case sheet has ten columns, including IDs | Too wide for review | Seven columns, with IDs hidden |
| Filing shows only what an imported sheet said for this case | Attorneys can’t see an organization’s record | Filing lists every past case the book knows |
| Building a list again goes back to the primary contacts | Your choices are lost | The list is saved with the case |
| One organization is added to a list by typing a rule with its ID | Slow | **Add to this case** button in the Find or edit window |
| You type the template’s path into the email sheet | One more thing to do in every export | Choose the template once per case |

## The attorney sheet

It follows the layout you described: headings in row 1, then a sub-header row for each category with its organizations beneath. This example is made up.

| Organization | Contact | Role | Email | Status | Filing | Notes |
| --- | --- | --- | --- | --- | --- | --- |
| **Advocacy Organizations** |  |  |  |  |  |  |
| Example Rights League | Ann Poe | Legal Director | ann@example.org |  | Filed in Smith v. Example (2019); Roe v. Sample (9th Cir. 2020) |  |
| Example Rights League | Cy Dunn | Staff Attorney | cy@example.org |  |  |  |
| **Academics** |  |  |  |  |  |  |
| Prof. Dee Lane | Dee Lane | Professor | dee@example.edu |  | Filed in Smith v. Example (2019) |  |

- **Source:** the case’s list, or any email sheet you pick. If you made the email sheet by hand, organizations the book doesn’t know go through the usual import review first.
- **Rows:** one for each contact you picked. The organization’s name repeats, so deleting or sorting rows can’t attach a contact to the wrong organization. The first contact listed gets the email and the others are in CC, as now.
- **Filing** is written in your own format from the past cases in the book.
- **Status** stays blank until outreach starts. **Notes** is blank for attorneys to use, and a setting can fill it with the book’s notes instead.
- **Look:** bold shaded sub-headers, wrapped text, and landscape pages one page wide. Headings repeat on each printed page, with the case name and date at the top.
- **Settings** hold the choice and order of columns, and which tag group makes the sub-headers.

## Bringing it back

Press **Bring back a sheet** and pick the edited file. The book compares it with the copy that went out and shows only the changes, on the same Review sheet that imports use. Nothing is saved until you press Apply, and the attorneys’ file is never changed.

| What the attorney did | What the book proposes |
| --- | --- |
| Deleted a row | Take the organization off this case’s list. It stays in the book, and its history says it was taken off in review |
| Struck a row through, or typed “no” or “remove” in Status | The same, but marked for you to confirm. Before outreach starts, “no” is not read as the organization declining |
| Added a row | A new organization or a match to one in the book, as in an import, under the sub-header it sits below |
| Corrected an email, role or name | Update that person. The old email is kept |
| Replaced one contact with another | Email the new person. The earlier contact stays in the book |
| Moved a row under another sub-header | Change its category for this case, and offer to add the matching tag |
| Wrote in Notes, or left an Excel comment | Show it beside the row and keep it with the case. It is never acted on |

**Safeguards**

- What is written on the row always wins over a hidden ID. Attorneys copy rows and type over them, and document-cleaning software can strip hidden columns, so matching also works from names and emails alone.
- If more than half the rows are missing, or nearly every row has changed category, the book stops and asks. That usually means the wrong file or a sorted sheet.
- Edited copies from two attorneys can be brought back one after the other. If both changed the same cell differently, you choose.
- The edited sheet has to come back as an Excel file. Marked-up Word or PDF copies can’t be read.

## The email sheet and generating emails

A **Generate emails** window in the Contact Book does the last step. It runs TemplateMerge’s own code, so templates, checks, reports and dated folders work as they do now.

1. **Choose the template and attachments.** They are remembered for the case.
2. **Get the email sheet.** It has a column for every `{Field}` and `[Section]` your template uses. The book fills the ones it knows, including `{Case}`, `{Court}`, `{Docket}` and `{Brief due}`. The rest are left for you to fill. The check in step 3 no longer warns about the book’s own ID columns.
3. **Check**, which lists problems without writing anything.
4. **Generate**, which saves the drafts in a new dated folder and marks those organizations *Drafted*.
5. **Mark as sent**, once they have gone out.

**After a review,** the new email sheet is a copy of your last one with only the changed rows touched. Tailored wording, cell formatting, attachments and settings carry over. If some organizations already have drafts or were contacted, the book asks whether to leave them out, so a second round doesn’t email anyone twice.

**Whether Excel may drive Outlook** is the one thing I can’t tell from here. TemplateMerge runs inside Outlook, which trusts it. The Contact Book runs in Excel, and [Microsoft’s rule](https://learn.microsoft.com/en-us/office/vba/outlook/how-to/security/security-behavior-of-the-outlook-object-model) is that outside programs get no warnings as long as Windows reports a healthy antivirus and IT hasn’t set Outlook to always warn. A one-minute macro, `ContactBookOutlookCheck`, answers it on your PC.

**If Outlook warns or refuses,** the Contact Book still writes the email sheet, with your template and attachments filled in, and puts it into the TemplateMerge window for you. You open that window in Outlook, then check and build there as you do today. The one thing lost is step 2’s matching of columns to your template, because the book can’t open the template without Outlook.

## Approaches considered

I recommend the first option in each group.

| Approach | What you get | Drawback |
| --- | --- | --- |
| **Sheets: the case’s list in the book is the hub (recommended)** | Either sheet can be written or read back at any time, and corrections improve the book for the next case | The book needs a few new columns and tables |
| Sheets: a plain converter between the two files | Quicker to build, and needs no book | Corrections stay in that one file, deletions are hard to tell from omissions, and two attorneys’ copies can’t be combined |
| **Emails: generated from the Contact Book (recommended)** | One window from list to drafts | Needs Outlook to accept Excel, which the check macro will show |
| Emails: handed to the TemplateMerge window in Outlook | Certain to work, because it is what you use today | One extra window, and the book can’t see which fields your template uses. This is the fallback |
| Emails: Excel starts the macro inside Outlook | Would look seamless | Not dependable: people [report it failing](https://learn.microsoft.com/en-us/archive/blogs/sachinsancheti/calling-outlook-vba-macro-from-outside-vbvbscriptc) in several Outlook versions |

## Build order and rules

Building starts once the current version passes its try-out on your work PC. Each step is usable on its own:

1. **Saved lists.** The list is kept with its case, with an **Add to this case** button. An existing book is backed up and then upgraded when you open it, so nothing has to be entered again.
2. **Attorney sheets,** written and brought back. From here on, attorney review works with the TemplateMerge window you already have.
3. **Generate emails** from the Contact Book.
4. The Supreme Court history, which was next in line, follows these.

The rules from the current version still hold:

- Nothing is ever sent, and nothing leaves the work PC.
- Files you or the attorneys made are only read. Every sheet the book writes is a new file.
- Every default is a setting or can be changed per row.
- The book is backed up before anything is applied to it.
- Each behavior above gets a test with made-up sheets. For example, a sheet brought back untouched must show no changes at all.

## Choices that are yours

I’ll go with the default unless you say otherwise. Each one can also be changed later in Settings.

| Question | Default | Other choice |
| --- | --- | --- |
| When does an organization count as contacted? | When you press **Mark as sent** | As soon as its email is generated |
| Which contacts do attorneys see? | Only the ones you picked for the case | Every current contact, with your picks marked |
