# Integration guide — embedding the questionnaire in an existing site

This guide takes the questionnaire from "cloned repo" to "working on the live
site". It assumes the existing site **cannot run PHP** (Wix, Squarespace, a
static/JS site, Webflow, …), so the questionnaire is hosted separately and
embedded with an `<iframe>`.

Read time: ~10 minutes. Two parts, and they can be done by two different
people:

| Part | What it covers | Who does it |
| --- | --- | --- |
| [Part 1](#part-1--host-the-questionnaire) | Put the questionnaire on a server of its own | whoever manages hosting |
| [Part 2](#part-2--embed-it-in-the-existing-site) | Paste one block into the existing site | whoever edits the site |

---

## What you are installing

Three pieces, two of which live on the questionnaire's own host:

```
 existing site (Wix / Squarespace / static)
   └── <iframe>  ──────────────┐
                               ▼
        questionnaire host (needs PHP + Python)
          PHP wizard  ── loopback ──▶  Python generator ──▶ takanon.docx
          (the form)                   (fills the Word template)
```

- The **PHP wizard** renders the form and is the only part the browser talks to.
- The **Python generator** fills the Word template. It listens on `127.0.0.1`
  only and is never reachable from the internet.
- Nothing is stored: answers are held in the browser, the document is built in
  memory and streamed straight to the user. No database, no uploads directory,
  no cleanup job.

### What the host needs

- PHP 8.0 or newer, with `curl` (`php -m | grep curl`).
- Python 3.9 or newer.
- The ability to keep a background process running (systemd, supervisor, or a
  panel's "background worker"). Plain shared hosting that only serves PHP
  files is **not** enough — the Python service needs to stay running.
- **HTTPS.** If the existing site is `https://`, the browser will refuse to
  load an `http://` iframe inside it, and the questionnaire will silently
  appear blank.

A small VPS, or a subdomain of the existing domain (e.g.
`takanon.example.co.il`) pointed at one, is the typical setup.

---

## Part 1 — host the questionnaire

### 1. Get the code

```bash
git clone <repository-url> /var/www/takanon
cd /var/www/takanon
```

### 2. Install the Python dependencies

```bash
python -m venv .venv && . .venv/bin/activate
pip install -r requirements.txt
```

### 3. Start the generator service

It refuses to start without a shared secret. Generate one and keep it — Part 1
step 4 needs the same value:

```bash
python -c "import secrets; print(secrets.token_hex(32))"
```

For a real deployment, run it under a proper WSGI server and let the process
manager hold the secret. A minimal systemd unit:

```ini
# /etc/systemd/system/takanon-generator.service
[Unit]
Description=Takanon document generator
After=network.target

[Service]
WorkingDirectory=/var/www/takanon/backend
Environment=BYLAWS_SHARED_SECRET=<the-secret-from-above>
ExecStart=/var/www/takanon/.venv/bin/gunicorn -w 2 -b 127.0.0.1:8877 --timeout 30 app:app
Restart=always
User=www-data

[Install]
WantedBy=multi-user.target
```

```bash
sudo systemctl enable --now takanon-generator
curl http://127.0.0.1:8877/health     # -> {"status":"ok"}
```

> `--timeout 30` matters: the generator does real work on a 500-paragraph
> template, and `backend/app.py` deliberately has no timeout of its own —
> that's the WSGI server's job.

### 4. Configure the PHP side

```bash
cp frontend/config.example.php frontend/config.php
```

Edit `frontend/config.php`:

```php
define('BYLAWS_SHARED_SECRET', '<the-same-secret-as-step-3>');
define('BYLAWS_SERVICE_URL', 'http://127.0.0.1:8877/generate');
define('BYLAWS_REQUEST_TIMEOUT', 30);

// Part 2 fills this in.
define('BYLAWS_ALLOWED_FRAME_ANCESTORS', []);
```

`config.php` is gitignored — it holds the secret and never gets committed.

### 5. Point the web server at `frontend/public`

That directory is the **only** one that may be web-reachable.
`frontend/lib/`, `frontend/config.php`, `backend/`, `schema/` and `template/`
must all stay outside the document root.

```nginx
server {
    server_name takanon.example.co.il;
    root /var/www/takanon/frontend/public;
    index index.php;

    location / {
        try_files $uri $uri/ /index.php?$query_string;
    }
    location ~ \.php$ {
        include fastcgi_params;
        fastcgi_pass unix:/run/php/php8.3-fpm.sock;
        fastcgi_param SCRIPT_FILENAME $document_root$fastcgi_script_name;
    }
}
```

Add HTTPS (certbot or whatever the host provides), then check it standalone:

```
https://takanon.example.co.il/index.php
```

You should get the Hebrew welcome screen. Click through and generate one
document before going near the existing site — if it works here, Part 2 is
just plumbing.

---

## Part 2 — embed it in the existing site

### 1. Allow the existing site to frame it

The wizard refuses to be framed by default. List the existing site's origin(s)
in `frontend/config.php`:

```php
define('BYLAWS_ALLOWED_FRAME_ANCESTORS', [
    'https://www.example.co.il',
    'https://example.co.il',      // list both if both resolve
]);
```

Scheme + host only — no trailing slash, no path. Include every hostname the
site actually answers on (with and without `www`), or the iframe will be blank
on the one you forgot.

### 2. Paste the snippet into the site

Copy the contents of [`frontend/embed-snippet.html`](../frontend/embed-snippet.html)
into an HTML/embed block on the page that should host the questionnaire, then
change the address in **two** places to your own host:

- the iframe's `src` → `https://takanon.example.co.il/index.php?embed=1`
- `WIZARD_ORIGIN` → `https://takanon.example.co.il`

Those two must agree exactly, or the auto-resize is ignored.

`?embed=1` drops the wizard's own page title and background so it sits inside
the existing site's design instead of looking like a page within a page.

### 3. What the snippet's script is for

An iframe does not grow with its contents. The wizard therefore measures
itself and posts its height to the host page, and the snippet applies it — so
the form gets one continuous page scroll instead of a scrollbar inside a
scrollbar. It also posts a request to scroll when the user changes step, since
the frame no longer has a scrollbar of its own to reset.

Both messages are sent only to the origins configured in step 1, and the
snippet ignores anything that isn't from the wizard.

**Without the script** the embed still works — set a fixed
`height` (e.g. `1400px`) on the iframe and it will scroll internally.

### Platform notes

| Platform | How | Caveat |
| --- | --- | --- |
| **Static site / hand-written HTML / Webflow** | Paste into the page HTML | Works fully. |
| **Squarespace** | Add a *Code Block*, paste | Works fully — code blocks run inline on the page. |
| **Wix** | Add *Embed a Widget* → *Embed HTML* → *Code* | Wix wraps your code in **its own** iframe with a height fixed in the editor. Auto-resize can only work inside that box, so drag the element's height to something generous (≈1500 px) and accept an internal scrollbar, or use *Embed a Site* pointing at the wizard URL. |
| **WordPress** (if the site later moves to it) | Custom HTML block | Works fully; a security plugin may add `X-Frame-Options` on the *wizard* host — see below. |

If the platform forces a `sandbox` attribute on the iframe, it needs at least
`allow-scripts allow-same-origin allow-forms allow-downloads allow-popups`.
Missing `allow-downloads` is the usual cause of "nothing happens when I click
generate" — the wizard shows a manual download link for exactly that case.

---

## Troubleshooting

| Symptom | Cause | Fix |
| --- | --- | --- |
| Iframe is blank / white | Origin missing from `BYLAWS_ALLOWED_FRAME_ANCESTORS`, or an `X-Frame-Options` header added by the host/panel | Add the origin (step 1). Check with `curl -I 'https://takanon.example.co.il/index.php?embed=1'` — you should see `Content-Security-Policy: frame-ancestors …` and **no** `X-Frame-Options`. The browser console on the host page names the exact reason. |
| Blank iframe, console says "Mixed Content" | `https` site framing an `http` wizard | Put HTTPS on the wizard host. |
| Iframe stuck at its initial height | `WIZARD_ORIGIN` doesn't match the iframe `src` exactly, or the platform re-wraps the embed (Wix) | Make the two strings identical; on Wix set a generous fixed height. |
| Two nested scrollbars | The resize script didn't load or was stripped by the site builder | Check the snippet's `<script>` survived; otherwise use a fixed height. |
| "נא להמתין" never finishes | Python service down or wrong secret | `curl http://127.0.0.1:8877/health`; confirm the secret matches on both sides; check the PHP error log. |
| Generation returns 500 | Template/schema mismatch after an edit | Rerun the regression test: `cd backend && python tests/test_generate.py` |
| Nothing downloads on click | Sandboxed iframe blocking downloads | Use the manual download link the wizard shows, and add `allow-downloads` to the sandbox. |
| Sidebar table-of-contents doesn't follow while scrolling | Expected with auto-resize — an auto-height frame has no scrollport for `position: sticky` to work against | Cosmetic; use a fixed-height iframe if the sticky sidebar matters more than the single page scroll. |

---

## Security checklist before going live

- [ ] `BYLAWS_SHARED_SECRET` is a real random value, identical on both sides,
      and not the `change-me` from the example file.
- [ ] The Python service answers on `127.0.0.1` only — from another machine,
      `curl http://takanon.example.co.il:8877/health` must fail.
- [ ] Only `frontend/public/` is web-reachable; `config.php` is not
      downloadable (`curl https://…/config.php` → 404).
- [ ] `BYLAWS_ALLOWED_FRAME_ANCESTORS` lists your origins and nothing else —
      it is what stops other sites from framing the questionnaire and
      presenting it as theirs.
- [ ] HTTPS on the wizard host.
- [ ] `config.php` is not in git (`git status` should not mention it).

---

## Changing the questionnaire later

The questionnaire and the document are generated from source files, so edits
happen there rather than in the wizard's HTML:

| To change | Edit | Then run |
| --- | --- | --- |
| A question, its wording, options, or when it appears | `schema/source/*.yaml` | `python schema/build_schema.py` |
| The document's text or which clauses are optional | `template/build_template.py` | `python template/build_template.py` |

After either, run the regression test and restart the Python service:

```bash
cd backend && python tests/test_generate.py
sudo systemctl restart takanon-generator
```

The PHP side picks up `schema/schema.json` on the next request — no restart
needed. See [architecture.md](architecture.md) for how the pieces fit
together and why the numbering strategy works the way it does.
