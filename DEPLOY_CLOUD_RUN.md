# Running WISE on Google Cloud Run

How to serve WISE from the Irrigation Explorer Google Cloud project, deployed straight from this
GitHub repository. Every merge to `main` then updates the site automatically, as Render does today.

## What is in the repository for this
| File | Purpose |
|---|---|
| `Procfile` | Start command: `gunicorn --bind :$PORT --workers 1 --threads 8 --timeout 0 app:app` |
| `.python-version` | Python 3.12.10 (`pandas==2.2.2` in `requirements.txt` has no wheels for newer Python) |
| `requirements.txt` | Flask, gunicorn (and pandas) |

No Dockerfile is needed: Cloud Run builds the app with Google Cloud's Python buildpack.

The app keeps nothing on disk and stores no user data. It loads `data/app_data.json` (1.1 MB) and
the Excel template `reference/System_upgrade_v6_1_2.xlsm` (4.7 MB) at start-up. It refuses to start
if the two do not belong together (SHA-256 check).

## One-time setup (Google Cloud console, about 15 minutes)
1. **Cloud Run → Deploy container → Service → "Continuously deploy from a repository (source or
   function)" → Set up with Cloud Build.**
2. **Repository provider:** GitHub.
   - Authenticate, then install the Google Cloud Build app on `k-ramaswamy/wise-irrigation-tool`.
   - Karthik approves this on GitHub; it gives Cloud Build read access to this one repository only.
3. **Branch:** `^main$`.
4. **Build type:** Go, Node.js, Python, Java, .NET Core, Ruby or PHP via Google Cloud's buildpacks.
   - Leave the build context directory as `/`.
   - Leave the entrypoint blank; the `Procfile` is used.
5. **Service settings:**
   | Setting | Value |
   |---|---|
   | Service name | `wise` |
   | Region | same as Irrigation Explorer (e.g. `us-central1`) |
   | Authentication | Allow unauthenticated invocations (public tool) |
   | CPU allocation | Only during request processing |
   | Memory / CPU | 512 MiB / 1 |
   | Minimum instances | 0 (no cost when idle, a few seconds to start); 1 keeps it warm for a small monthly charge |
   | Maximum instances | 3 |
   | Container port | 8080 (default) |
6. **Create.** The first build takes a few minutes. Cloud Run then shows a `https://wise-….run.app`
   address.

## Web address under irrigationexplorer.org
The simplest choice is a subdomain, **`wise.irrigationexplorer.org`**:
1. **Cloud Run → Manage custom domains → Add mapping:** service `wise`, domain
   `wise.irrigationexplorer.org`.
2. **DNS:** add the record Cloud Run shows. It is a `CNAME wise → ghs.googlehosted.com.`, the same
   target `irrigationexplorer.org` already uses.
3. **Certificate:** Google issues the HTTPS certificate automatically (up to about an hour).

A path such as `irrigationexplorer.org/wise` is also possible. It needs a rewrite on whatever serves
the main site (e.g. a Firebase Hosting rewrite to the `wise` service, or a load balancer), and the
app's links assume it sits at the root, so the subdomain is less work.

## Checks after the first deploy
- The footer reads `System_upgrade_v6_1_2.xlsm · SHA-256 e142ef73c282`, the workbook of record.
- Calculate works for a Michigan farm.
- **Download as Excel** returns a file that opens in Excel.
- Karthik can also run his 55-case Excel comparison against the new address.

## After it works
- Point the Irrigation Explorer links (Tools page, footer, home-page story) to the new address.
- The Render service (`wise-irrigation-tool.onrender.com`) can then be switched off, or kept as a
  backup. Both deploy from the same `main` branch, so they always run the same code.
