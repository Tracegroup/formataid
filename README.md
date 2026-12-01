# TCG Format Assist

Upload a drafted report (.docx in any layout) and download it formatted to TCG report standards: TCG cover, contents, letterhead and sign-off, heading, text and list styles, table shading and indents, and removal of manual overrides and stray empty lines. The wording is never changed.

## How it works

1. The browser uploads the file straight to S3 using a presigned URL. Vercel can't accept request bodies over 4.5 MB.
2. `POST /api/jobs` runs `lib/formatter` (`processReport`). Drafts started from the TCG template (TCG cover table and `Text` styles) are **restyled in place**; anything else is **rebuilt into the template**.

   Rebuild (`rebuild.ts`):
   - **Document map and details** (`details.ts`, `details-ai.ts`): Claude finds where the body, sign-off, Limitations and appendices start, and reads the cover details (title, project reference, date, building, address, corporation, prepared/reviewed by). Every value must appear word-for-word in the report or it is dropped with a warning; block positions are checked against rules, which are also the fallback when Claude fails.
   - **Assembly** (`template-fill.ts`, `merge.ts`, `parts.ts`): the output starts as a copy of the template. Its sample content is removed, the cover and sign-off are filled in, and the report's body, Limitations and appendices are moved in with their images, footnotes, comments, lists and styles. The original cover, contents, sign-off and headers/footers are dropped and listed as "Replaced" in the change log. The contents page is rebuilt from the headings; each appendix gets its own `A<n>-` page numbering. Signature images are never copied.
   - The body is then classified, styled and verified as below (the moved blocks' text must be identical).

   Restyle in place:
   - **Regions** (`extract.ts`): the cover, table of contents, signature block and appendices are left untouched. Only the report body and Limitations are formatted.
   - **Classification** (`classify.ts`): Claude labels each paragraph (H1–H5, body, bullet, numbered, caption, closing) and each table (data, photo, keep). If Claude fails, rule-based `roles.ts` is used instead and the job shows a warning.
   - **Styles** (`numbering.ts`, `styles-sync.ts`): the template's style definitions and heading/bullet lists are copied into the document from `templates/tcg-report-template.docx`.
   - **Rules** (`apply.ts`): formatting is applied deterministically. Body text gets `Text{n}` for the heading level above it. Bullets go on the TCG list, indented to their section. Tables get the TCG header and row shading and the section indent.
   - **Verification** (`verify.ts`): all text, tracked changes, comments, images and tables are compared before and after. If anything differs, the job fails and nothing is saved.
3. The formatted file is stored in S3 and downloaded through a presigned link.

**TMG Quarterly Report** (`/quarterly`, `POST /api/quarterly`, `lib/quarterly`): combines up to four monthly mechanical and/or four monthly electrical Maintenance Review Reports into one report in `templates/tmg-quarterly-template.docx`.
- Reports can be Word or PDF. `pdf-ai.ts`: Claude transcribes a PDF (text or scan) into the same fields. Its wording cannot be guaranteed, so every PDF is listed under “Check before issuing”.
- `parse.ts` reads the cover, Key Issues and tracker tables. Each tracker is cumulative, so key issues and the issue tracker are copied word-for-word from the latest report of each discipline, and all counts come from it.
- `narrative-ai.ts`: Claude writes the timeline, system health and forward look. Any figure that is in none of the reports is flagged, and the contractors' names must appear word-for-word.
- `build.ts` assembles the document and cross-checks the sources: reports for different buildings are refused; mismatched months, cover counts and renamed or removed items are listed under “Check before issuing”.

All TCG constants (indents, colours, table sizes) live in `lib/formatter/standards.ts`.

## Accounts

Auth is the same as meetagent, but uses its own `formatassist` database:
- There is no self sign-up.
- A super admin creates users under **Users** and shares the one-time password shown there.
- Each user sets their own password at first sign-in.

Roles:

| Role | Can do |
|---|---|
| `user` | Format reports; see their own history. |
| `admin` | Also sees everyone's history and AI usage. |
| `super_admin` | Also manages users and chooses the Claude model. |

## Local development

```bash
cp .env.example .env.local   # fill in values
npm install
npm run seed                 # creates the first super admin from SUPERADMIN_*
npm run dev
```

Other commands:
- `npm test`: engine unit tests.
- `npm run format -- "samples/Report.docx" [--claude] [--rebuild|--in-place]`: format a file from the command line. It writes `<name> - Formatted.docx` next to the input.

## Deploying to Vercel

1. Set every variable from `.env.example` in Vercel → Project → Settings → Environment Variables. Use a new `AUTH_SECRET`.
2. MongoDB Atlas → Network Access must allow Vercel (0.0.0.0/0). Run `npm run seed` once against the production database.
3. The S3 bucket's CORS configuration must allow `PUT` and `GET` from the app's Vercel domain (and `http://localhost:3000` for local dev). Without this, browser uploads fail.
4. Recommended: add an S3 lifecycle rule that expires objects under `formatassist/` after 30 days.
5. `/api/jobs` runs for up to 300 s (`maxDuration`). This needs a Vercel Pro plan, as proposalagent already uses.
