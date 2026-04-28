# OneNote to Notion Migration

This project is being built in isolated steps. Step 1 implements Microsoft Graph delegated OAuth for OneNote access and verifies the connection by listing notebook names.

## Step 1: Microsoft Graph Auth

1. Create an Azure app registration.
2. Add this redirect URI:

   ```text
   http://localhost:8000/callback
   ```

3. Add delegated Microsoft Graph permission:

   ```text
   Notes.Read
   ```

4. Copy `.env.example` to `.env` and fill:

   ```text
   MS_CLIENT_ID=
   MS_CLIENT_SECRET=
   MS_TENANT_ID=common
   ```

5. Install dependencies with Python 3.10 or newer:

   ```bash
   python3.10 -m pip install -r requirements.txt
   ```

6. Run auth:

   ```bash
   python3.10 onenote2notion.py auth
   ```

When auth succeeds, the script saves `MS_ACCESS_TOKEN`, `MS_REFRESH_TOKEN`, and `MS_TOKEN_EXPIRES_AT` to `.env`, then prints the OneNote notebook names available through Microsoft Graph.

## Step 2: Read OneNote Content

After Step 1 is confirmed working, read the first five pages from the `INSEAD Recovery` notebook:

```bash
python3.10 onenote2notion.py read --limit 5
```

To inspect what would be read without saving images to `media/`:

```bash
python3.10 onenote2notion.py read --limit 5 --dry-run
```

The reader:

- Finds the `INSEAD Recovery` notebook.
- Recursively lists sections and section groups.
- Fetches each page's full HTML content.
- Extracts title, plain text, and image tags.
- Saves fetched images to `media/{pageId}_{index}.png` unless `--dry-run` is used.
- Builds page objects shaped as `{title, period, subject, type, images, text}`.

## Phase 1: Download OneNote to Local Cache

Download all Graph content once into `cache/`:

```bash
python3.10 onenote2notion.py download
```

Test a small batch:

```bash
python3.10 onenote2notion.py download --limit 5
```

Resume behavior:

- Page HTML is saved at `cache/{section}/{pageId}/content.html`.
- Images are saved at `cache/{section}/{pageId}/images/1.png`, `2.png`, etc.
- `cache/manifest.json` is updated after each page.
- Existing cached HTML is reused on rerun.
- Missing images for a partially cached page are downloaded on rerun.

## Phase 2: Upload Cache to Notion

Before running the writer, create a Notion integration and database:

1. Create an internal integration at <https://www.notion.so/my-integrations>.
   - Enable content insert capability.
   - Enable content update capability so new select option names can be added while pages are created.
2. Copy its internal integration token into `.env` as `NOTION_TOKEN`.
3. In Notion, create a full-page database with these properties:
   - `Title` as the title property.
   - `Period` as a select property.
   - `Subject` as a select property.
   - `Type` as a select property.
   - Optional, but tidy: pre-create `Period` options `0`, `1`, `2`, `3`, `4`, `5` and `Type` options `Case`, `Exam`, `My Notes`, `Handout`.
4. Open the database as a full page, use `Share` or `...`, add your integration under connections, and confirm it has access.
5. Copy the database URL and extract the database ID. It is the long UUID-like string in the URL before `?v=`.
6. Put the database ID into `.env` as `NOTION_DATABASE_ID`.
7. Create a free Cloudinary account at <https://cloudinary.com>.
8. From the Cloudinary dashboard, copy your cloud name into `.env` as `CLOUDINARY_CLOUD_NAME`.
9. Go to Settings -> Upload -> Add upload preset, set signing mode to `Unsigned`, save it, and copy the preset name into `.env` as `CLOUDINARY_UPLOAD_PRESET`.

Dry-run the cached upload:

```bash
python3.10 onenote2notion.py upload --limit 5 --dry-run
```

Write a small batch:

```bash
python3.10 onenote2notion.py upload --limit 5
```

Upload the whole cached notebook:

```bash
python3.10 onenote2notion.py upload
```

Retry only pages that failed in the previous upload run:

```bash
python3.10 onenote2notion.py upload --failed-only
```

The upload phase makes no Microsoft Graph calls. It reads `cache/manifest.json`, uploads local images to Cloudinary with unsigned upload to obtain public HTTPS URLs, then inserts those URLs as external image blocks in each Notion page. Failed pages or failed image uploads are logged and the migration continues.

Upload runs store retry state in `cache/manifest.json`:

- `last_upload_failed_page_ids`
- `upload_status`
