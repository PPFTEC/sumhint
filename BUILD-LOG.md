# Build log

What existed before the AWS Agent Toolkit, and what was built with it. Shortened from the notes written on each day. Until the evening of 25 December 2026 the app had a working name, Overtyped. All times are CET.

## Before the toolkit (24 and 25 December 2026)

Written with Claude Code, with no AWS plugin, AWS CLI or AWS account. Nothing was published.

- The calculation engine in `src/`, the first page in `web/` and most of the tests.
- Two reviews found problems while the tests were green. All 24 findings of the second one were repaired (`test/review.test.ts`, `dates.test.ts`, `reading.test.ts`).

## With the toolkit

**25 December, installed.** `aws-core` 1.4.0 from the AWS Agent Toolkit, with its skill `aws-amplify`, and AWS CLI 2.44.8. Sign-in with `aws login`, region eu-north-1, free plan. Claude Code read the skill's files and followed them; the skill chose Amplify Gen 3.

**17:29, first deploy.** A test page on the preview environment, to see that the path works.

**17:31 to 17:50, the team record, on a local stack.** Sign-up with a confirmed address, password reset, teams, an invitation link, and decisions that can only be added. Five tables with row level security.
- From the skill: grants and policies in one migration file, a warning about policies that read their own table (hence the `private` schema), and a lint that asked for two indexes.
- Found by our own tests and repaired in later migrations: a removed person could come back with the old link; their name vanished from their decisions; a team whose owner deleted the account stayed behind, and nobody could delete it.
- Four access rules were broken on purpose, one at a time. The tests noticed each one.

**17:55 to 18:15, the privacy page.** Written from what the database really stores. That showed that sign-in keeps the internet address and the browser of each session, which our own tables do not mention.

**18:08 to 18:20, the real app on preview.** Backend created, 4 migrations applied, 32 seconds. The access tests ran against AWS too: 10 passed.
- Found only on AWS: after a reload the team's decisions were missing. The file opened faster than the server said who is signed in, and nobody looked again. On the local stack the server always answered first. Repaired.

**19:43 to 19:56, Excel for the web.** The example was changed and saved there: SumHint and Excel gave the same total with the formula back (1,757,552). Excel opened our corrected copy without a repair message.

**23:26 to 23:35, the name SumHint.** Another name in `amplify.jsonc` makes a new app, so the old one was deleted afterwards.

**26 December, 09:44, production.** `aws amplifygen3 deploy -e production`: 4 migrations, 32 seconds, https://sumhint.amplify.app. `db lint` had no findings (it could not check the plpgsql functions). Rules and tables are the same as on preview. A caller who is not signed in can neither read nor write any of the five tables. A real sign-up letter arrived.
