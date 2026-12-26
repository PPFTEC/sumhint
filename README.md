# SumHint

**Someone typed a number over a formula. SumHint shows what it did to the total, before you approve it.**

Live app: https://sumhint.amplify.app
Entry for the AWS "Amplify Your Ideas" competition, category Workplace Efficiency.

## Who it is for

The person who approves a budget that somebody else built: a finance lead, an owner of a small company, a project manager. The spreadsheet looks right, because a typed number looks exactly like a calculated one.

## What it does

1. Open an .xlsx file, or press **Try the example budget**.
2. The first line is the answer: what the typed number that matters most does to the final result. In the example, 140,400 typed over `=B5*C5*12` hides 46,800 of cost, and the sheet says "Within the limit" when the budget is over it.
3. Every other typed number that sits where a formula belongs is listed with its own effect.
4. You decide. Put the formula back, or keep the number and write why. A typed number can be right: in the example, one month is rent-free. Or copy a question to the person who made the file.
5. Save a corrected copy. It is opened again and compared with your file cell by cell. Your original file stays as it is.

With an earlier version of the same file, SumHint knows the old formula instead of suggesting it, and says what it gave then.

The file is read inside your browser and is not uploaded. No AI finds or calculates anything, so the same file always gives the same answer.

**With a team:** press **Your team**, create an account and send a colleague the link. Everybody in the team sees who kept which number, when and why, and is asked again when it changes. Stored are the file name, the cell, the typed value, what the formula gave, the reason, the person and the time, never the spreadsheet. Only members of the team can read it. Nobody can change a decision, only add a new one. The owner can delete the whole team with its record.

## Run it yourself

You need Node 22 or newer.

    git clone https://github.com/PPFTEC/sumhint.git
    cd sumhint
    npm ci --ignore-scripts
    npm run dev
    npm test

The tests need nothing else. With LibreOffice installed, `UPDATE_TRUTH=1 npm test` asks it for every right answer again, `UPDATE_EXAMPLE=1 npm test` lets it write the two example files again, and `SOFFICE=none npm test` runs without it. `HEAVY_FULL=1 npm test` takes the large workbooks at full size.

Without a backend the page works alone and offers no team record. To run it with one you need Docker and the AWS CLI:

    aws amplifygen3 local run    # page, database, sign-in and a test mailbox on your computer
    npx vitest run test/backend  # made-up people try what each may and may not do

To put your own copy online, sign in with `aws login`, then run `aws amplifygen3 deploy`. It goes to a preview address, creates the backend and applies `migrations/`. `aws amplifygen3 deploy -e production` publishes it. Change `web/privacy.html` first: it names the person responsible. `AWS_AMPLIFY_TELEMETRY=0` switches the tool's telemetry off.

## How it is built

| Part | Where | What it does |
| --- | --- | --- |
| Reading | `src/workbook.ts`, `parts.ts`, `plain.ts` | cells, tables, named ranges, hidden rows and sheets |
| Finding | `src/find.ts`, `sheets.ts`, `versions.ts` | typed numbers in a run of matching formulas, in a table column, across sheets with one layout, in a summary of sheets, in a row of totals, or against an earlier version |
| Calculating | `src/calc.ts`, `functions.ts`, `operators.ts`, `growing.ts`, `impact.ts` | puts the formula back and recalculates only what depends on it |
| Checking | `src/check.ts` | calculates every formula of the file again and says how many give what the file shows |
| Words | `src/words.ts` | every sentence that depends on the file, so the tests read them too |
| Correcting | `src/patch.ts` | writes the chosen cells into a copy |
| Page | `web/` | the calculation runs in a worker, with progress and a Stop button |
| Amplify | `amplify.jsonc`, `migrations/`, `web/backend.ts`, `web/team.ts` | sign-in, teams and the record of decisions; the rules for who may read and write are in the database |

## The team record

The backend is an AWS Amplify Gen 3 backend: Postgres, sign-in and a Data API, described by `migrations/` and `amplify.jsonc`. The browser talks to it directly, so the rules in the database are the protection.

- Stored: file name, cell, typed value, what the formula gave, reason, person, time. Also names, emails and teams. Never the spreadsheet.
- Nothing is loaded or sent before somebody opens the team part. The names of a team's files are compared in the browser, so the name of an open file is sent only when somebody presses Share.
- Only members read a team's record. A decision is only added, never changed or removed; the person and the time come from the sign-in and the clock. The owner can delete the whole team with its record.
- A person joins with a link that works for 14 days. When somebody leaves, they lose access and the link changes. Their name stays with their decisions until their account is deleted.
- Two files can have one name. The record is used by itself only when at least half of its numbers still stand in the file; otherwise the page asks.

`web/privacy.html` tells people what is stored, why and how long. Change it together with `migrations/` and `amplify.jsonc`.

`src/team.ts` holds these rules, `web/backend.ts` every request, `web/team.ts` the screens. `npx vitest run test/backend` signs up made-up people on the local backend and tries what each of them may and may not do; without a running backend it is skipped.

## How we know the numbers are right

- LibreOffice is the second opinion. 582 single formulas, 130 invented budgets (each once right and once typed over), 2,223 day counts and ten harder workbooks are calculated by both, and the tests compare the answers. SumHint answers only for the 236 functions compared this way.
- Corrected copies are opened and recalculated by LibreOffice as well.
- 57 rules in the code were broken on purpose, one at a time. The tests missed four at first; the missing tests were added.
- Before it shows a difference, every formula on the way must give what the file shows. Where one does not, the page names the result it cannot calculate and why.

## What it cannot do

- One small budget saved by Excel for the web was tested (`test/excel.test.ts`), and Excel for the web opened the corrected copy without a repair message. Larger files and the Excel desktop program are not tested yet. Safari, Firefox and screen readers are not tested.
- Not looked for: a number typed inside a formula, as in `=B5*1.05+2000`. A number typed over a formula that stood alone is found only with an earlier version of the file.
- OFFSET, INDIRECT and ranges that end in INDEX(...): the page cannot see which cells they use. It counts them and says that an effect can be missing.
- Not calculated: FILTER, SORT, UNIQUE, LET, LAMBDA and the other functions that fill several cells, VDB, LINEST, database functions such as DSUM, GETPIVOTDATA, TODAY and RAND, links to other files, circular formulas, what-if tables (their formulas are read, so what depends on them is named). The saved value is used, and the page says which result it cannot vouch for.
- Pivot tables change only when Excel refreshes them. The page says so where a pivot table reads a typed number, and does not show the effect.
- Numbers written as text the way of one country ("1.250,00", "$40", "3/4/2026") are not guessed.
- Old .xls files, files with a password and files over 25 MB are refused with an explanation.
- `npm audit` names one advisory in better-auth, which the AWS client uses, about sign-in by phone number (GHSA-q747-mqgr-4gh7). It had no fix on 26 December 2026. SumHint does not offer phone sign-in.

## What existed before the AWS Agent Toolkit

The calculation engine and a first page were written on 24 and 25 December 2026, before the toolkit was installed, and were never published. The sign-in, the team record with its database rules, the privacy page and the deployment were built by following the toolkit's Amplify skill. `BUILD-LOG.md` shows both parts with dates.

## Licence

MIT, see `LICENSE`. Uses SheetJS (Apache-2.0), fast-formula-parser (MIT), fflate (MIT) and IBM Plex (OFL-1.1). The build writes the licences of everything in the page into `licences.txt`.
