# Deep Search for Access

Finds a word anywhere in the design of an Access database and can replace it. Typical uses: renaming a field and finding every query, form, report and line of code that still uses the old name; finding where a message box text comes from; checking whether a table is used at all before deleting it.

It searches the design, not the data stored in your tables.

![Search results](design/screen-results.png)

## Install

1. Download `DeepSearch.accda` from the [releases](../../releases) or from [msaccessexpert.com](https://msaccessexpert.com/tools/access-find-and-replace-add-in/).
   If Windows marked the file as blocked: right-click it > Properties > tick Unblock > OK.
2. Open any database in Access.
3. Database Tools > Add-ins > Add-in Manager > Add New..., choose `DeepSearch.accda`, then Close.
4. Start it from Database Tools > Add-ins > Deep Search.

Requires Access 2010 or later, including Microsoft 365. It has no API declarations, so the same file runs in 32-bit and 64-bit Access. Tested on Microsoft 365 (64-bit).

## What it searches

| Where | What is read | A result looks like |
|---|---|---|
| Tables | table and field names, captions, descriptions, default values, validation rules and text, row sources, formats, input masks, calculated expressions, relationships | Field 'Qty', Validation Rule |
| Queries | name, description, SQL line by line | SQL, line 3 |
| Forms and reports | every text property of the object, its sections and controls, embedded macros | Text box 'txtTotal', Control Source |
| Macros | the full macro text | Macro, line 4 |
| VBA | every standard module, class module, form and report module | Line 120, Sub cmdSave_Click |

## Replace

Untick the rows you want to keep, type the new text and press "Replace ticked". A backup of the database is saved next to it first (the name ends in `_backup_` and the date and time); to undo, close the database and go back to that copy. Rows Access will not let the add-in change (macro actions, embedded macros, linked tables, relationships) are shown with the reason and have to be changed by hand. After replacing in code, run Debug > Compile.

![Replace](design/screen-replace.png)

## Build from source

The add-in is plain VBA in `src/`. `build.ps1` opens Access hidden, loads the four modules into a new `.accda` and builds the forms and the add-in registration (`USysRegInfo`) from `dsBuild.bas`:

```powershell
powershell -ExecutionPolicy Bypass -File build.ps1
```

`test/run-tests.ps1` builds a test database (`test/fixture.bas`) with a marker word planted in every place the add-in should find it, then checks the search, whole-word and match-case options, replace, the backup and the skipped-row messages.
