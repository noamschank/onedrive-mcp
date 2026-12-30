# OneDrive connector for Claude

Work with your OneDrive files in Claude, including **voice mode in the Claude phone app**: ask Claude to
find a document, read you a judgment or your seminar paper, and change, comment on or save files, while
you walk. Built for law students and lawyers who live in Word and PDF.

- **Read:** PDF (with OCR for scanned pages in German, French and English), Word (numbered paragraphs,
  footnotes, comments), PowerPoint (with speaker notes), Excel, plain text.
- **Search the text:** Ctrl+F in one document, or one search across all your documents ("where does
  Canaris write about teleological reduction?"), with page, paragraph or footnote and a snippet.
- **Change Word documents:** directly or as **tracked changes**, with *italic* and **bold** in new text, and add
  **comments** under your name.
- **Footnotes:** change, insert, delete and move them by the number you see in Word. If numbers shift, you get a list
  of typed references such as "(Anm. 34)" that may no longer fit.
  Footnotes, citations, fields and formatting you do not touch stay as they were.
- **Mark up PDFs:** highlight a passage and attach a note, or put a note in the margin. Saved into the
  PDF, so every PDF viewer shows it.
- **More:** edit PowerPoint text and Excel cells, save new files and folders, rename and move files,
  delete single files, show which files were read or changed.
- **Safe by design:** Claude can only reach **one folder** of your OneDrive, asks before every change
  (for Word: "direct or tracked?"), never overwrites, deletes only single files (never folders) after you
  confirm, and refuses to save over a version that changed elsewhere. OneDrive's version history and
  recycle bin (30 days) are your undo.

```
Claude (phone, desktop, web) ──HTTPS──> your small server at Fly.io ──Microsoft Graph──> OneDrive: Apps/<your app>
```

Cost: about **$1–2 a month** at [Fly.io](https://fly.io) (the server sleeps when idle and wakes in a few
seconds). Microsoft's side is free. You need a private Microsoft account with OneDrive, Claude with custom
connectors, and a Mac or Linux computer for the setup (about 30 minutes, once).

## Tools

| Tool | What it does |
|---|---|
| `list_folder`, `search_files` | Browse and find files by name |
| `find_in_file` | Ctrl+F in one document: every match with page (PDF, plus the printed page if the PDF has page labels), ¶ or footnote (Word), slide or row |
| `search_text` | Search the text of all documents (or one folder): which files match, where, with snippets |
| `read_file` | Read PDF, Word (with footnotes, tracked changes and comments, on request with formatting), PowerPoint, Excel, text (long files in parts) |
| `pdf_page_images` | Show pages of a PDF or Word file as images (scans, handwriting, layout) |
| `check_references` | Does "Meier (Anm. 12)" or "a. a. O." point to a footnote that cites Meier in full? |
| `compare_word` | What differs between two Word files, or a file and an earlier version of it: text, footnotes, formatting |
| `list_versions`, `restore_version` | Earlier versions kept by OneDrive; bring one back (the present one stays in the history) |
| `review_changes` | Accept or reject tracked changes, single ones or all (also by author), footnotes included |
| `replace_in_word` | Find and replace in the whole document with footnotes; always shows a preview of all hits first |
| `edit_word` | Replace text (also around a footnote mark), format it; insert, delete, move, split, join and format paragraphs; change, insert, delete and move footnotes; `mode`: `direct` or `tracked` |
| `comment_word` | Add comments to words, paragraphs or footnotes (placed at the mark, because Word shows none inside footnotes); answer, resolve, reopen, delete |
| `annotate_pdf` | Highlight a quoted passage (with an optional note) or add a margin note on a PDF page |
| `edit_powerpoint`, `edit_excel` | Replace slide text, set cell values |
| `create_upload_link` | Save any finished file (PDF, image, Word, ...) unchanged, up to 10 MB: a one-time link to which Claude sends the file from its code workspace; overwrites an existing file only if asked to and if it has not changed since |
| `upload_file` | The same without a code workspace, for small files: base64, in parts if needed; same rule for overwriting; returns size and SHA-256 |
| `create_file`, `create_folder` | New .docx, .xlsx, .md, .txt, .csv; never overwrites |
| `create_download_link` | A private link to download one file: works once, for 10 minutes; no OneDrive sharing |
| `copy_file`, `word_to_pdf` | Copy a file; save a Word file as PDF (converted by Microsoft); never overwrites |
| `move_file` | Rename or move a file or folder inside the app folder; never overwrites, keeps the file type |
| `delete_file` | Delete one file (never a folder); needs the file's exact name as confirmation; recycle bin keeps it 30 days |
| `activity_log` | Which files were read or changed, and when |

## Setup

### 1. Prepare

- A [Fly.io](https://fly.io) account (needs a credit card) and `flyctl`:
  ```bash
  curl -L https://fly.io/install.sh | sh
  ~/.fly/bin/flyctl auth login
  ```
- This repository and the first run of the setup script. It reserves your server address and prints your
  **redirect URI**, which Azure needs in the next step:
  ```bash
  git clone https://github.com/noamschank/onedrive-mcp && cd onedrive-mcp
  ./setup.sh
  ```

### 2. Register the app with Microsoft (Azure portal)

Use your **private** Microsoft account. Tip: do all of this in a **private/incognito window** (Chrome works
best), so a work or university account in your browser does not get in the way.

1. Go to [portal.azure.com](https://portal.azure.com) and sign in.
   - *"Selected user account does not exist in tenant 'Microsoft Services'"*: your account has no Azure
     directory yet. Sign up once at [azure.microsoft.com/free](https://azure.microsoft.com/free) (free; it
     may ask for a phone number and a card to verify you). Decline every paid upgrade. The app registration
     stays free after the 30-day trial ends.
   - *"Interaction required" / AADSTS50058*: cookies are blocked (Safari private windows do this). Use a
     Chrome or Firefox private window.
2. Search for **App registrations** → **+ New registration**:
   - **Name:** e.g. `Claude-Files`. Your OneDrive folder will be called `Apps/<this name>`.
   - **Supported account types:** **Personal Microsoft accounts only**.
   - **Redirect URI:** platform **Web**, the address `./setup.sh` printed
     (`https://onedrive-mcp-….fly.dev/ms/callback`).
   - **Register.** Note the **Application (client) ID** on the next page.
3. **API permissions:** remove `User.Read` (… → Remove permission). **+ Add a permission** → Microsoft
   Graph → **Delegated permissions** → tick **Files.ReadWrite.AppFolder** and **offline_access** → Add.
   These two must be the only ones. Do **not** add `Files.ReadWrite` or `Files.ReadWrite.All` (whole
   OneDrive); the connector refuses to run if Microsoft grants them.
4. **Certificates & secrets** → **+ New client secret**, 24 months → **Add**. Copy the **Value** column
   right away (it is shown once; the "Secret ID" is not needed).

### 3. Deploy

Run the setup script again and answer its questions (client ID, app name, your name for comments, the
secret value; typing the secret is hidden):

```bash
./setup.sh
```

It creates an encrypted 1 GB volume, stores the secret and a new random **connector passphrase** as Fly.io
secrets (on a Mac the passphrase also goes into your Keychain:
`security find-generic-password -s onedrive-mcp -w | pbcopy` copies it), and deploys.

### 4. Connect OneDrive (once)

Open `https://<your-app>.fly.dev/ms/login`, paste the passphrase, sign in with your private Microsoft
account and accept (it should only ask for "its own app folder" and to keep access; Microsoft may call the
app unverified, because it is your own). The page ends with *Connected* and the folder name. The folder
appears in OneDrive as soon as something is saved into it. Microsoft ends this sign-in after about 90 days
without use; then open the page again.

### 5. Add it to Claude

Claude → **Settings → Connectors → Add custom connector**: name `OneDrive`, URL
`https://<your-app>.fly.dev/mcp` → **Add** → **Connect**, paste the passphrase → **Allow Claude access**.
It then works on your phone too. Try: *"What's in my OneDrive folder?"*

For saving PDFs and images, Claude's code workspace must be able to reach your server: in Claude's settings for
code execution, allow network access and add `<your-app>.fly.dev` to the allowed domains.

Then move the folders Claude should work with into `OneDrive/Apps/<app name>` (in Finder, Explorer or at
onedrive.com). Sharing links keep working after the move.

## Security

- **Least privilege at Microsoft:** `Files.ReadWrite.AppFolder` only. A stolen token reaches nothing but
  that one folder. The connector checks the granted scope on every token refresh and stops if it is wider.
- **Login:** OAuth 2.1 with PKCE and dynamic client registration; only Claude's redirect addresses are
  accepted; you enter the passphrase once. Five wrong passphrases in 15 minutes lock logins for 15 minutes
  (persisted across restarts). Tokens are stored only as SHA-256 hashes. Requests for any other host name
  are refused.
- **Secrets:** the Azure client secret and the passphrase are Fly.io secrets, never in the repository. The
  Microsoft refresh token is a file readable only by the connector (mode 0600) on the encrypted volume.
- **Isolation:** its own Fly.io app (own VM, volume, secrets). The process runs as an unprivileged user
  with no capabilities and `no_new_privs`. Only HTTPS is reachable; there is no SSH server on the internet.
- **Upload links:** a 256-bit random token (stored only as a SHA-256 hash, never logged), one attempt, 10 minutes,
  one path, size and SHA-256. The address only takes a PUT; it can't read, list or overwrite anything.
- **Activity log:** every read, change and creation is logged to `/data/audit.log` and the Fly.io logs,
  with file names and actions, never contents. Search queries are logged (like file-name searches).
- **Search index:** to make full-text search fast, the text extracted from your documents is kept in
  `/data/textindex.sqlite` (mode 0600) on the encrypted volume, one entry per file version. Files removed
  from the app folder are dropped from it at the next search of the whole folder. To clear it:
  `flyctl ssh console --app <app> -C "rm /data/textindex.sqlite"`.
- **Prompt injection:** Claude is told to treat document text as content, not instructions, and must ask
  before every change. Keep that in mind when reading files from others.
- Turn on two-factor login for your Fly.io, GitHub and Microsoft accounts: they are the real keys.

## Limits

- Word: text that crosses a footnote mark, field, link or someone else's tracked change cannot be replaced
  in one piece (the tool says so). Moving a footnote works only as a direct change. A footnote that a Word
  cross-reference points at can be moved but not deleted. Typed references ("Anm. 34") are reported, never changed.
  If Word restarts the numbers per page or section, the connector counts through the whole document. Old `.doc/.ppt/.xls` files:
  save them as `.docx/.pptx/.xlsx` first.
- Excel workbooks with charts, pictures, pivot tables or macros can be read but not edited (the editing
  library would drop those parts).
- Claude can send about 64 KB per call, so `upload_file` needs many calls for a big file (1 MB: about 16-22). Parts
  wait on the server's volume and are deleted once the file is saved, or 24 hours after the last part.
- PDF highlights need a text layer. On scanned pages without one, `annotate_pdf` can add a margin note
  but cannot highlight. Password-protected PDFs can't be annotated.
- `search_files` looks at names; `search_text` and `find_in_file` look at the text. The first full-text
  search reads every document once (it answers after about 40 seconds with what it has and keeps reading
  in the background); later searches are quick. Scanned pages are read with OCR in the background, a few
  seconds per page, so a long scan becomes searchable over some minutes. Files over 60 MB are not read.
- Matching ignores case, accents and line breaks, and joins words split by a hyphen at a line end.
- No conflict merging: `read_file` returns a `version`; the Word tools need it back. If the file changed since Claude
  read it, the save is refused and Claude reads it again.
- OneDrive names can't contain `?`. The OneDrive app on a Mac stores such a name with `&#x3f;` instead; the connector
  accepts and shows `?`.

## Maintenance

- Update (also pulls current security updates into the image): `git pull && ~/.fly/bin/flyctl deploy --remote-only`
- Logs: `~/.fly/bin/flyctl logs --app <app>`. Activity log:
  `~/.fly/bin/flyctl ssh console --app <app> -C "tail -50 /data/audit.log"`
- Sign every Claude session out: set a new `CONNECTOR_PASSPHRASE` with `flyctl secrets set` and deploy.
- The Azure secret expires after 24 months: create a new one in Azure and set `MS_CLIENT_SECRET` again.
- Tests: `uv run --python 3.13 --with-requirements requirements.txt --with pytest pytest -q tests`
- Check uploads against the real server (Mac with the OneDrive app):
  `uv run --python 3.13 --with-requirements requirements.txt python tests/live_check.py`

### Deploy on every push (optional)

The workflow `.github/workflows/deploy.yml` runs the tests on every push. On a push to `main` it then
deploys to Fly.io, but only if the tests pass. That way you can change the connector without your computer,
e.g. from a Claude Code session on your phone. It needs two repository secrets on your fork (GitHub →
Settings → Secrets and variables → Actions), set once from the repository folder on your computer:

```bash
~/.fly/bin/flyctl tokens create deploy --app <app> | gh secret set FLY_API_TOKEN
gh secret set FLY_TOML < fly.toml
```

`FLY_TOML` holds your local `fly.toml`, which stays out of the repository. After you change `fly.toml`,
set the secret again. Without the two secrets, the deploy step fails and the tests still run.

## License

AGPL-3.0 (like PyMuPDF, which it uses). By Noam Schank; also see the
[Claude connector for Anki](https://github.com/noamschank/anki-mcp).
