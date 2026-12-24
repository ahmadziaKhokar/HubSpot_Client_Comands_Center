# HubSpot Client Commands Center

Self-contained local dashboard for managing HubSpot client work, daily routine checks, and tasks.
Pure Python 3 standard library — no npm, no frameworks, no external runtime dependencies.

## Run the dashboard

```bash
cd dashboard
python3 bin/hubweb.py
# open http://127.0.0.1:5050
```

Other entry points:

```bash
python3 dashboard/bin/hub.py dashboard     # terminal dashboard
python3 dashboard/bin/hub.py ui            # GTK task UI (requires PyGObject)
python3 dashboard/bin/hub.py daily         # generate daily log
python3 dashboard/bin/hub.py sync-tracker  # regenerate WORKSPACE_TRACKER.md
bash dashboard/new-client.sh <slug>        # scaffold an isolated client folder
```

Set `HUBSPOT_WORKSPACE=/path/to/existing/workspace` to point all data paths at an
existing live workspace; otherwise everything is stored inside this repository's
`dashboard/` folder.

## Layout

- `dashboard/bin/hubweb.py` — local HTTP server + full web UI (HTML/CSS/JS + REST API)
- `dashboard/bin/hub.py` — shared core: task store, routine checklist, client status, tracker, daily log
- `dashboard/bin/hubui.py` — GTK desktop task UI
- `dashboard/bin/{hub,boot,nag,ai-sync}` — shell wrappers
- `dashboard/config/routine.md` — daily checklist items
- `dashboard/config/hub.conf` — nag/sync timing settings
- `dashboard/_templates/client-starter/` — template for new client folders
- `dashboard/templates/dashboard.html` — standalone HTML template
- `dashboard/Image Compresor/image_tool.py` — local image compression utility
- `dashboard/scanner.py`, `dashboard/new-client.sh`, `dashboard/create-client-gui.sh` — helpers
- `dashboard/tasks.json` — task data store (starts empty)

Generated at runtime (git-ignored): `.state/`, `logs/`, `clients/`, `.opencode/`, `WORKSPACE_TRACKER.md`.

No credentials, client data, or local logs are committed.
