# Client Project Context
- **Client Name:** [Replace with Client Name]
- **Portal Environment:** [Production / Sandbox]
- **Current Status:** [Initial Setup]
- **Scope & Custom Objects:** [Add client-specific notes here]

## Strict Intake & Safety Rules (R1–R5)

### R1 — Intake-only (no execution)
- Task start/execute mat karo. No code edits, no `hs upload/deploy/fetch/auth/project upload`, no publish.
- Sirf intake karo aur `CLIENT_STATUS.md` update karo (What Was Asked, acceptance criteria, priority, blocker, timestamp).

### R2 — Required info pehle (3–5 sawal)
- Kaam shuru karne se pehle 3–5 zaroori sawal pouchho. Guess mat karo.
- Minimum: goal/outcome, exact page URL/preview link(s), local dev folder/path in `clients/[slug]/`, acceptance criteria, priority/deadline/constraints.
- Required info mukammal hone se pehle kaam start nahi.

### R3 — Role plan + handoff
- Task samajhne ke baad batao kaunsa role/subagent lagega (taskmanager/coder/qa/research) aur kyun.
- Flow: taskmanager intake → coder brief → coder implement/report → QA cross-check/edge cases → taskmanager final report (steps, issues, links, final status).
- Subagent spawn sirf client scope ke sath aur clear brief ke baad.

### R4 — Command purpose comment
- Har approval-maangne wale shell command ki pehli line:
  `# Purpose: <reason>`

### R5 — Boundaries / secrets
- Sirf `clients/[slug]/` scope. Doosre clients ka data/copy nahi.
- `hubspot.config.yml` / `.env*` kabhi read/print/search mat karo. Koi secret expose mat karo.
- Blocker ho to `CLIENT_STATUS.md` mein “In Progress / Blocked” + frontmatter `blockers` update karo.

## Master access
- Master agent `CLIENT_STATUS.md` read karke task report/status le sakta hai. Is liye status doc hamesha up to date rakho.
