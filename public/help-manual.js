/**
 * HubSpot Client Commands Center — Complete User Manual & Help Guide
 * Shared UMD module:
 *   - Browser: attaches window.HELP_MANUAL_DATA
 *   - Node.js (server.js): exports HELP_MANUAL_DATA (always loaded for the AI Assistant by default)
 *
 * Strictly public product documentation — contains ZERO client data, tokens, or secrets.
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module && module.exports) {
    module.exports = api;
  }
  if (typeof globalThis !== 'undefined') {
    globalThis.HELP_MANUAL_DATA = api;
  } else if (typeof root !== 'undefined' && root) {
    root.HELP_MANUAL_DATA = api;
  }
}(typeof globalThis !== 'undefined' ? globalThis : (typeof self !== 'undefined' ? self : this), function () {
  const CATEGORIES = [
    { id: 'all', label: 'All Topics' },
    { id: 'getting-started', label: 'Getting Started' },
    { id: 'tasks-views', label: 'Tasks & Views' },
    { id: 'clients-git', label: 'Clients & Git' },
    { id: 'emails-reports', label: 'Emails & Reports' },
    { id: 'docs-tools', label: 'Docs, Tools & CLI' },
    { id: 'cms-bulk', label: 'CMS Bulk Editor' },
    { id: 'ai-audit', label: 'AI Assistant & Audit' },
    { id: 'search-shortcuts', label: 'Search & Shortcuts' },
    { id: 'security-settings', label: 'Security & Settings' },
  ];

  const CONTEXT_SUGGESTIONS = [
    'client status',
    'urgent tasks',
    'blocked',
    'how to sync email',
    'github push',
    'cms bulk edit',
    'find and replace',
    'create client',
    'terminal command',
    'app lock recovery',
    'backup',
    'weekly report',
  ];

  const ENTRIES = [
    // ================================================================
    // 1. GETTING STARTED & DAILY OVERVIEW
    // ================================================================
    {
      id: 'gs-overview',
      category: 'getting-started',
      title: 'Daily Overview Dashboard',
      summary: 'Your executive home screen showing open tasks, urgent blockers, client progress, email status, and active timers at a glance.',
      why: 'Gives you an instant morning health check across every client without clicking into separate boards or inboxes.',
      where: 'Sidebar → Overview (also the first tab in the top bar and mobile tabs).',
      how: [
        'Click Overview in the left sidebar or top bar.',
        'Use the filter buttons (All, Urgent, Blocked, Overdue, Due Today) to narrow the task snapshot.',
        'Click any client row or task item to jump directly into its workspace or detail drawer.',
        'Collapse or expand individual panels using the section header toggle to keep your screen compact.',
      ],
      example: 'Every Monday at 9 AM, open Overview, click Overdue, and immediately see which client deliverables need attention first.',
      shortcut: '1',
      view: 'overview',
      keywords: ['overview', 'dashboard', 'home', 'summary', 'client status', 'status', 'progress', 'urgent', 'overdue', 'blocked', 'today', 'morning', 'health check', 'kpi'],
    },
    {
      id: 'gs-demo-data',
      category: 'getting-started',
      title: 'Add or Clear Demo Data',
      summary: 'Load realistic sample clients, tasks, subtasks, docs, assets, tools, time logs, and emails to explore the app safely.',
      why: 'Lets you practice workflows like drag-and-drop, reports, CMS dry-runs, and context search without touching real client records.',
      where: 'Top bar → Add Demo Data / Clear Demo Data button (can be hidden in Settings → Workspace Modules).',
      how: [
        'Click Add Demo Data in the top action bar to populate sample client workspaces such as acme-solar.',
        'Explore boards, documents, reports, and search across the sample data.',
        'Click Clear Demo Data when ready to remove only demo-flagged entries and start clean.',
      ],
      example: 'Testing the Weekly Client Status Update Generator for the first time? Add Demo Data, generate a report, then clear demo data afterward.',
      safety: 'Demo records are isolated from live Google Sheets sync unless you manually push them yourself.',
      action: 'toggleDemoData',
      keywords: ['demo', 'sample', 'test data', 'sandbox', 'clear demo', 'add demo', 'practice', 'onboarding'],
    },
    {
      id: 'gs-daily-checklist',
      category: 'getting-started',
      title: 'Daily Routine Checklist',
      summary: 'A repeatable morning checklist pinned above your task board to build consistent daily habits.',
      why: 'Prevents small recurring steps (checking urgent emails, confirming staging builds, logging hours) from slipping through the cracks.',
      where: 'Sidebar → Daily Checklist (also visible above Board, List, Calendar, Gantt, and Table views).',
      how: [
        'Click Daily Checklist in the left sidebar to scroll right to the checklist panel.',
        'Check off each morning routine item as you finish it.',
        'Use the top-bar collapse chevron if you want to hide the checklist and filters for a full-screen board view.',
      ],
      example: 'Check off "Review high-urgency client emails" and "Confirm Git status before editing" before opening your first task.',
      view: 'daily',
      keywords: ['daily', 'checklist', 'routine', 'morning', 'habit', 'workflow', 'standup'],
    },
    {
      id: 'gs-navigation',
      category: 'getting-started',
      title: 'Sidebar, Flyout Rail & Top Area Collapse',
      summary: 'Switch smoothly between collapsed icon rail, expanded sidebar, mobile quick tabs, and full-viewport board mode.',
      why: 'Maximizes horizontal room when working on wide Kanban boards, Gantt charts, tables, or the CMS Bulk Editor.',
      where: 'Bottom of left sidebar → Collapse/Expand Sidebar button; Top-right header → Chevron toggle (on board views).',
      how: [
        'Click the bottom-left Collapse Sidebar button to shrink the navigation into a compact icon rail.',
        'Hover any icon in the collapsed rail to reveal its quick flyout menu.',
        'When viewing a single client Board, List, Calendar, Gantt, or Table, click the top-right chevron button to hide/show top filters and briefing strips.',
      ],
      example: 'On a 13-inch laptop, collapse the sidebar and hide the top filters strip to see all Kanban columns side by side.',
      keywords: ['sidebar', 'collapse', 'expand', 'rail', 'flyout', 'full screen', 'viewport', 'mobile', 'navigation', 'layout'],
    },

    // ================================================================
    // 2. TASKS, KANBAN BOARD & ALL TASK VIEWS
    // ================================================================
    {
      id: 'task-create',
      category: 'tasks-views',
      title: 'Quick Add & Create Tasks',
      summary: 'Create a task for any client with title, status column, priority level, due date, blocker reason, and detailed notes.',
      why: 'Captures client requests immediately before they get buried in email threads or chat messages.',
      where: 'Sidebar → Quick Add Task, client quick rail → + New Task, or press N anywhere.',
      how: [
        'Click Quick Add Task (or press N).',
        'Select the target client workspace, enter a clear task title, and choose status (Backlog, Next, In Progress, Revision, Blocked, Done).',
        'Set priority (Low, Normal, High, Urgent) and optional due date.',
        'Add notes or blocker details if needed, then click Save.',
      ],
      example: 'Press N → choose acme-solar → title "Fix mobile hero button wrap" → Priority: High → Due: Friday → Save.',
      shortcut: 'N',
      action: 'openAddTask',
      keywords: ['new task', 'add task', 'create task', 'quick add', 'todo', 'ticket', 'due date', 'priority'],
    },
    {
      id: 'task-board-dnd',
      category: 'tasks-views',
      title: 'Kanban Task Board & Real-Time Drag-and-Drop',
      summary: 'Move and reorder task cards across columns with live HubSpot Design Manager-style visual feedback.',
      why: 'Lets you re-prioritize work visually and immediately see which card will shift up, shift down, or change status.',
      where: 'Sidebar → Task Board (or top view tabs → Board).',
      how: [
        'Open Task Board and optionally pick a specific client under Client Projects.',
        'Click and hold any task card to pick it up—the card lifts and follows your cursor in real time.',
        'Drag over a column to highlight the target column; drag between cards to watch neighboring cards shift up/down around the drop slot.',
        'Release to save the new status and exact order immediately (or press Ctrl+Z to undo).',
      ],
      example: 'Drag "Update pricing table" from Backlog straight above "QA footer links" in In Progress so it sits at the top of today’s queue.',
      shortcut: '2',
      view: 'board',
      keywords: ['board', 'kanban', 'drag', 'drop', 'dnd', 'reorder', 'column', 'move task', 'status', 'shift', 'card'],
    },
    {
      id: 'task-list-table-gantt-cal',
      category: 'tasks-views',
      title: 'List, Table, Calendar & Gantt Views',
      summary: 'Four additional ways to inspect and manage the exact same client tasks—grouped, sortable, date-mapped, or timeline-based.',
      why: 'Different questions need different lenses: spreadsheets for sorting, calendars for deadlines, timelines for project pacing.',
      where: 'Top navigation bar sub-tabs (List, Calendar, Gantt, Table) or mobile quick view tabs.',
      how: [
        'List: View tasks grouped cleanly by status with inline quick metadata and click-to-open details.',
        'Table: Click any column header (Due Date, Priority, Status, Client) to sort quickly like a spreadsheet.',
        'Calendar: See tasks plotted by due date alongside synced Google Calendar meetings. Click a day or event to inspect details.',
        'Gantt: Scroll and adjust the zoom slider to review overlapping task timelines across clients.',
      ],
      example: 'Switch to Calendar before a client check-in call to spot if two launches collide on the same Thursday.',
      shortcut: '3 / 4 / 5',
      view: 'list',
      keywords: ['list', 'table', 'calendar', 'gantt', 'timeline', 'schedule', 'sort', 'spreadsheet', 'meeting', 'deadline', 'due dates'],
    },
    {
      id: 'task-detail-subtasks',
      category: 'tasks-views',
      title: 'Task Detail Drawer, Subtasks, Tree & Attachments',
      summary: 'Full editing window for a task including description, blocker notes, nested subtasks, comments, attached docs/files, and waterfall tree view.',
      why: 'Keeps every requirement, file, conversation, and multi-step checklist linked inside one single task card.',
      where: 'Click any task card in Overview, Board, List, Calendar, Gantt, or Table. Press W for the Waterfall Subtask Tree.',
      how: [
        'Click a task card to open its detail modal.',
        'Edit title, client, status, priority, due date, blocker reason, or notes—changes save reliably.',
        'Add nested subtasks inside the checklist section and check them off as work completes.',
        'Use + Upload or + Link in the Task Assets section to attach client files, Figma links, or staging URLs directly to the task.',
        'Click Waterfall Tree (or press W) to inspect nested subtask dependencies visually.',
      ],
      example: 'Open "Homepage Redesign", add subtasks for Header, Hero, and Footer QA, attach the Figma link, and log time directly from the same window.',
      shortcut: 'W',
      view: 'board',
      keywords: ['detail', 'edit task', 'subtask', 'checklist', 'waterfall tree', 'attachment', 'upload file', 'comment', 'blocker', 'notes', 'timer'],
    },
    {
      id: 'task-timer',
      category: 'tasks-views',
      title: 'Built-In Task Time Tracker',
      summary: 'Start a live timer on any task and save elapsed minutes automatically into task history and client reports.',
      why: 'Tracks real client hours accurately without opening a separate stopwatch or billing app.',
      where: 'Inside any Task Detail window → Start Timer; active timer chip appears in the top bar.',
      how: [
        'Open a task and click Start Timer.',
        'Work anywhere in the dashboard—the running clock stays visible in the top header chip.',
        'Click the timer chip to jump back to the task, or click ■ Stop & Save to log the minutes into the task total.',
      ],
      example: 'Start the timer when debugging a HubL template, stop it 45 minutes later, and the logged time flows right into the Weekly Status Update.',
      view: 'board',
      keywords: ['timer', 'time tracking', 'hours', 'minutes', 'log time', 'billing', 'stopwatch', 'duration', 'active timer'],
    },
    {
      id: 'task-undo-columns',
      category: 'tasks-views',
      title: 'Undo Last Action & Custom Status Columns',
      summary: 'Safely reverse recent edits, moves, deletes, or doc saves with Ctrl+Z, and customize column colors or extra workflow columns.',
      why: 'Removes fear of accidental clicks and lets you match the Kanban board to your agency’s real delivery process.',
      where: 'Top bar → Undo arrow button (Ctrl+Z); Board/Settings → column customization controls.',
      how: [
        'Press Ctrl+Z (or click the top-bar Undo arrow) immediately after moving, editing, or archiving an item.',
        'To customize a toast action, click the Undo button shown in the bottom notification toast.',
        'Adjust column accent colors or add custom columns to reflect stages like "Client QA" or "Ready for Launch".',
      ],
      example: 'Accidentally dragged a task to Done instead of Revision? Press Ctrl+Z and it snaps right back to its previous column and position.',
      shortcut: 'Ctrl+Z',
      view: 'board',
      keywords: ['undo', 'revert', 'mistake', 'ctrl+z', 'column', 'custom column', 'status color', 'board settings'],
    },

    // ================================================================
    // 3. CLIENTS, GIT/GITHUB STATUS & HUMAN CONSENT GATE
    // ================================================================
    {
      id: 'client-create',
      category: 'clients-git',
      title: 'New Client Wizard & Left-Nav Status Badges',
      summary: 'Create an isolated client workspace with HubSpot portal details, local folder, Git/GitHub toggle, and live HS / GH badges in the sidebar.',
      why: 'Keeps every client’s tasks, docs, links, Git commands, and status completely separated and easy to scan.',
      where: 'Sidebar → New Client (below Quick Add Task); Client Projects list in sidebar.',
      how: [
        'Click New Client in the left sidebar.',
        'Enter the client slug (e.g., acme-solar), phase, HubSpot Portal ID, CLI account alias, and local project folder.',
        'Check or uncheck Git tracking: connect a GitHub repo OR keep Local Git Only for mistake-safe tracking and quick reverts.',
        'Save—your client immediately appears under Client Projects with HS (HubSpot) and GH (Git/GitHub) status badges (green = live/synced, orange = warning/out of sync, red = disconnected/error).',
      ],
      example: 'Add client "northstar-health" with Local Git enabled and no GitHub URL yet—you can still track code edits and revert safely locally.',
      action: 'openNewClientWizard',
      keywords: ['new client', 'add client', 'create client', 'client status', 'hs badge', 'gh badge', 'green badge', 'orange badge', 'red badge', 'portal id', 'client projects', 'slug', 'filter client'],
    },
    {
      id: 'client-quick-rail',
      category: 'clients-git',
      title: 'Right-Side Client Quick Actions & Reference Rail',
      summary: 'A collapsible per-client link rail holding HubSpot Dashboard, Edit Pages, Staging, Live site, Figma, Docs, and Local Dev shortcuts.',
      why: 'Puts every bookmark for the active client one click away so you stop hunting through browser tabs.',
      where: 'Select any specific client in Client Projects → right side of the Task Board.',
      how: [
        'Click a client under Client Projects in the sidebar.',
        'Click the right-edge "‹ Links" tab to expand the Quick Actions rail.',
        'Click + Add to save HubSpot, Edit, Staging, Live, Figma, or Docs URLs with notes and copy/edit/remove buttons.',
        'Use the bottom shortcuts to create a task, open client Docs/Assets, or open the Local Dev & Git panel.',
      ],
      example: 'Save "Edit Home Page", "Staging URL", and "Brand Figma" for acme-solar so switching to that client loads all three links immediately.',
      view: 'board',
      keywords: ['quick rail', 'quick links', 'bookmarks', 'staging', 'figma', 'hubspot link', 'client links', 'local dev'],
    },
    {
      id: 'client-git-github',
      category: 'clients-git',
      title: 'Git / GitHub Status, Local Git & Quick Revert',
      summary: 'Built-in Git status panel with safe read-only checks, linked GitHub repo actions, custom per-client Git commands, and local-only revert commands.',
      why: 'Tracks code changes and gives you a fast, safe rollback command if an edit breaks a HubSpot theme—even without a linked GitHub repository.',
      where: 'Select a client → Local Dev / Git panel (or open Tools & Commands / Client Projects settings).',
      how: [
        'Open a client’s Local Dev & Git panel.',
        'Toggle between GitHub-linked repo or Local Git Only if no remote repository exists.',
        'Run read-only status checks (git status, git log, git diff) freely to verify state.',
        'Use Quick Revert actions to restore the last clean local commit if a mistake occurs.',
        'Click + Add Custom Git Command to attach reusable client-specific Git shortcuts with automatic risk classification.',
      ],
      example: 'Broke a CSS module while editing acme-solar locally? Open its Git panel, copy the Quick Revert command through the Human Consent Gate, and roll back cleanly.',
      safety: 'All push, pull, fetch, reset, revert, restore, checkout, clean, rebase, or rm actions ALWAYS require the Human Consent Gate—AI agents can never trigger or override them.',
      view: 'tools',
      keywords: ['git', 'github', 'repo', 'repository', 'local git', 'revert', 'rollback', 'push', 'pull', 'fetch', 'sync status', 'branch', 'commit', 'client status', 'gh badge'],
    },
    {
      id: 'human-consent-gate',
      category: 'clients-git',
      title: 'Human Consent Gate (Push, Pull, Revert & Live Sync)',
      summary: 'Mandatory human-only review dialog before copying or downloading any command that pushes, pulls, reverts, or affects live HubSpot/GitHub projects.',
      why: 'Guarantees no accidental click or AI assistant can ever overwrite live client code or push unreviewed changes.',
      where: 'Appears automatically whenever you trigger a high-risk Git, GitHub, HubSpot CLI upload/fetch, or revert action.',
      how: [
        'Inspect the exact command preview, client target, and risk level displayed inside the gate.',
        'Check both acknowledgment boxes confirming you are a human reviewing the exact impact.',
        'Type CONFIRM (or the client slug) when required for remote/destructive actions.',
        'Click Approve & Copy, Download .command (macOS), or Download .bat (Windows).',
      ],
      example: 'Before running `git push origin main` on acme-solar, the gate displays the exact command and unlocks Copy only after both checkboxes and typed confirmation.',
      safety: 'AI assistants are strictly blocked from bypassing or executing commands behind this gate.',
      view: 'tools',
      keywords: ['consent', 'human gate', 'approval', 'push', 'pull', 'live', 'production', 'safety', 'permission', 'override', 'confirm'],
    },
    {
      id: 'client-status-check',
      category: 'clients-git',
      title: 'How to Check Any Client Status Fast',
      summary: 'Multiple ways to check a client’s live task health, blockers, HubSpot portal sync, Git status, and recent emails in seconds.',
      why: 'Gives you an accurate answer right when a client asks "Where are we at?" on Slack, email, or a live call.',
      where: 'Sidebar Client Projects (HS/GH badges), Overview tab, Critical & Support tab, Updates & Reports, or Ctrl+K Smart Context Search.',
      how: [
        'Check the sidebar HS / GH colored badges next to the client name (green = synced, orange = warning/pending, red = disconnected).',
        'Press Ctrl+K (or open this Help Guide search) and type the client slug (e.g., "acme-solar") or "client status" to see open, urgent, and blocked counts live.',
        'Click the client name under Client Projects to filter Overview and Task Board to that client alone.',
        'Open Updates & Reports to produce a polished email-ready summary of done, active, and blocked items.',
      ],
      example: 'Type "client status" right here in the Help Guide search bar to pull up every client’s live open, urgent, and blocked task counts immediately.',
      shortcut: 'Ctrl+K',
      view: 'overview',
      keywords: ['client status', 'status', 'check status', 'progress', 'where are we', 'health', 'sync', 'open tasks', 'urgent', 'blocked', 'client summary', 'portal status'],
    },

    // ================================================================
    // 4. EMAIL ACTIVITY, CRITICAL ALERTS & UPDATES / REPORTS
    // ================================================================
    {
      id: 'email-activity',
      category: 'emails-reports',
      title: 'Email Activity Inbox & Read-Only Gmail Sync',
      summary: 'Sync client emails read-only from Gmail, match them automatically to clients, and review urgency classifications plus AI summaries.',
      why: 'Turns scattered client inbox messages into organized, client-grouped action items without leaving the Command Center.',
      where: 'Sidebar → Email Activity; Top bar → Sync Email button and Sync Schedule dropdown.',
      how: [
        'Click Sync Email in the top bar (or choose a schedule like Every 30m in the top sync dropdown).',
        'Open Email Activity to filter by All, Unread, Needs Reply, or High Urgency, and group by Client or Date.',
        'Expand any email summary to read plain-English action items or open the original message safely in Gmail.',
        'Configure matching rules (domains, keywords, senders) under Settings & Rules.',
      ],
      example: 'Sync Email spots an urgent email from a client domain saying "checkout button broken on staging", flags it HIGH urgency, and notifies your bell icon.',
      safety: 'Email sync is strictly read-only—this app never sends emails automatically without you copying or composing them yourself.',
      view: 'activity',
      keywords: ['email', 'gmail', 'sync email', 'inbox', 'unread', 'needs reply', 'urgency', 'email summary', 'matching rules', 'schedule', 'auto sync'],
    },
    {
      id: 'critical-support',
      category: 'emails-reports',
      title: 'Critical & Support Escalations + Notification Bell',
      summary: 'Focused queue gathering every blocked task, overdue deliverable, urgent priority item, and high-urgency email in one place.',
      why: 'Ensures emergencies surface instantly—even while the workspace lock screen is active.',
      where: 'Sidebar → Critical & Support; Top bar → Notification Bell icon.',
      how: [
        'Check the numeric red badge on Critical & Support or the top-right bell icon.',
        'Open Critical & Support to triage blocked, overdue, and urgent items across all clients.',
        'Click any entry to open its task detail window or original email summary and clear the blocker.',
      ],
      example: 'When a client sends an outage report, it lights up the bell icon immediately so you can resolve it before routine backlog tasks.',
      view: 'support',
      keywords: ['critical', 'support', 'alert', 'notification', 'bell', 'urgent', 'blocked', 'overdue', 'escalation', 'emergency', 'priority'],
    },
    {
      id: 'updates-reports',
      category: 'emails-reports',
      title: 'Weekly Client Status Update Generator & Daily Log',
      summary: 'Generate polished daily logs and client-ready weekly status emails summarizing completed, active, blocked, and logged hours.',
      why: 'Saves 20–30 minutes of manual status writing every Friday while keeping updates accurate and professional.',
      where: 'Sidebar → Updates & Reports; Sidebar Admin → Generate Daily Log.',
      how: [
        'Open Updates & Reports and choose a client (or All Clients) and timeframe.',
        'Review the auto-compiled email subject, completed wins, in-progress items, blockers, and logged time.',
        'Click Copy Email, Download Markdown, or Open in Document Editor to refine and save it in Docs & Assets.',
        'Click Generate Daily Log in the Admin sidebar section to snapshot today’s progress.',
      ],
      example: 'Before Friday wrap-up, pick acme-solar in Updates & Reports, copy the polished update, and paste it straight into your client email thread.',
      shortcut: '6',
      view: 'updates',
      keywords: ['updates', 'reports', 'weekly update', 'weekly report', 'status update', 'client update', 'daily log', 'summary', 'email draft', 'markdown', 'export report'],
    },

    // ================================================================
    // 5. DOCS, ASSETS, TOOLS, TERMINAL, FLOWCHART & HUBSPOT CLI
    // ================================================================
    {
      id: 'docs-editor',
      category: 'docs-tools',
      title: 'Rich Document Editor (Client Docs & Notes)',
      summary: 'Create, organize, pin, search, and export client documentation, meeting notes, specs, and status updates inside the workspace.',
      why: 'Keeps living project specs, launch checklists, and update drafts searchable right alongside the tasks they describe.',
      where: 'Sidebar → Docs & Assets → Editor tab.',
      how: [
        'Open Docs & Assets and click + New Document (or choose Update template).',
        'Pick the client, category, and status (draft/final), then write using the rich toolbar (bold, headings, lists, links, checklists, code blocks).',
        'Click Insert Client Tasks to embed a live task snapshot straight into the document.',
        'Pin important docs to keep them on top, duplicate drafts, or export any doc to Markdown (.md).',
      ],
      example: 'Write a "Launch QA Checklist" doc for acme-solar; later, search any word inside that doc using Ctrl+K to jump straight back to it.',
      view: 'docs',
      keywords: ['docs', 'document', 'editor', 'notes', 'meeting notes', 'markdown', 'pin', 'spec', 'export md', 'rich text'],
    },
    {
      id: 'client-assets',
      category: 'docs-tools',
      title: 'Client Assets File Manager',
      summary: 'Drag-and-drop file uploads (images, SVG, PDF, CSS/HTML/JS, JSON, MD up to 1.2 MB) and external links (Figma, Drive, staging) linked to tasks.',
      why: 'Centralizes client logos, brand sheets, mockups, and reference code files without losing links in old emails.',
      where: 'Sidebar → Docs & Assets → Assets tab; also embedded inside every Task Detail window.',
      how: [
        'Open Docs & Assets → Assets and drag files into the dropzone (or click Browse Files).',
        'For large files, click + Add URL / Artifact to save Figma, Google Drive, or staging links.',
        'Filter by folder (Brand, Designs, Code, Deliverables, Links) and toggle between Grid or List view.',
        'Open any asset preview to attach/detach it directly from client tasks.',
      ],
      example: 'Upload a client’s hero SVG logo once in Assets, then attach it to three different landing-page tasks for quick access.',
      view: 'docs',
      keywords: ['assets', 'files', 'upload', 'drag drop', 'attachment', 'figma', 'pdf', 'svg', 'image', 'folder', 'link', 'artifact'],
    },
    {
      id: 'tools-quick-commands',
      category: 'docs-tools',
      title: 'Tools Hub, Sticky Quick Commands Bar & Quick Terminal',
      summary: 'Manage client portal tools and add custom command buttons on a toggleable sticky top bar that open an integrated terminal drawer.',
      why: 'Lets you run frequent dev checks, builds, or inspection commands in one click without typing long paths every time.',
      where: 'Sidebar → Tools; Top bar → Terminal icon (`>_`) toggles the Sticky Quick Commands Bar ON/OFF.',
      how: [
        'Click the terminal icon in the top-right header to toggle the sticky Quick Commands bar on or off.',
        'Add custom command buttons with a label, command text, working folder, and optional description.',
        'Click any command button on the sticky bar to open the Quick Terminal drawer and run it.',
        'Use the Tools view to organize client portals, copy-only commands, and local shortcuts.',
      ],
      example: 'Turn ON the Sticky Quick Commands bar, add a "Check Node Version" or "Build Preview" button, and run it in one click from any view.',
      safety: 'Custom commands and local tools are completely isolated from the AI assistant—human use only.',
      view: 'tools',
      keywords: ['tools', 'quick commands', 'sticky bar', 'terminal', 'command bar', 'custom command', 'run command', 'shortcut', 'console', 'cli runner'],
    },
    {
      id: 'hubspot-cli',
      category: 'docs-tools',
      title: 'HubSpot CLI v8 Command Center',
      summary: 'Library of copy-ready HubSpot CLI v8 commands automatically populated with each client’s portal account and theme folder.',
      why: 'Eliminates typos in portal names and flags when working with HubSpot local theme development.',
      where: 'Sidebar → HubSpot CLI.',
      how: [
        'Open HubSpot CLI and choose the target client from the dropdown.',
        'Filter commands by category (Setup, Project, CMS, Logs, Validation).',
        'Click Copy to open the formatted copy popup (remote upload/fetch commands pass through the Human Consent Gate first).',
        'Check your recent copy log to see which commands were run for each client.',
      ],
      example: 'Select acme-solar, click the "List HubSpot root" command, copy the exact portal-scoped command, and paste into your local terminal.',
      view: 'cli',
      keywords: ['hubspot cli', 'cli', 'hs cli', 'v8', 'hs cms', 'command', 'copy command', 'portal', 'account alias', 'theme'],
    },
    {
      id: 'system-flowchart',
      category: 'docs-tools',
      title: 'Interactive System Waterfall Flowchart',
      summary: 'Dark-mode visual map tracing every workspace step, technology, integration loop, and recovery path—with custom node support.',
      why: 'Helps you understand how data flows from Gmail and local storage through Sheets sync, AI planning, and safety gates.',
      where: 'Sidebar → Flowchart.',
      how: [
        'Open Flowchart in the left sidebar.',
        'Click any node to inspect its inputs, outputs, connected loops, and failure recovery steps.',
        'Add custom feature nodes if you extend your agency workflow.',
      ],
      example: 'Onboarding a new teammate? Walk them through the Flowchart view for a 2-minute bird’s-eye view of the entire Command Center.',
      view: 'flowchart',
      keywords: ['flowchart', 'diagram', 'waterfall', 'map', 'architecture', 'workflow map', 'spiderweb', 'how it works'],
    },

    // ================================================================
    // 6. HUBSPOT CMS BULK PAGE EDITOR
    // ================================================================
    {
      id: 'cms-bulk-overview',
      category: 'cms-bulk',
      title: 'CMS Bulk Editor — Overview & Offline Dry-Run Mode',
      summary: 'Safely inspect, edit, clone, and create HubSpot CMS site pages and landing pages in bulk—strictly as drafts or staging clones.',
      why: 'Updates dozens of HubSpot pages in minutes instead of opening each page editor manually one by one.',
      where: 'Sidebar → CMS Bulk Editor (or mobile tab → CMS Bulk).',
      how: [
        'Pick a client and choose Site Pages or Landing Pages.',
        'Click Load Live Pages (requires server env var HUBSPOT_TOKEN_<CLIENT_SLUG> with content scope) OR click Load Sample Pages (Dry-Run) to test safely offline.',
        'Switch between the 5 bulk modes below, select target pages, and click Queue to stage edits.',
        'Click Review & Push Drafts to open the mandatory Human Diff Review Gate.',
      ],
      example: 'No HubSpot token set yet? Click Load Sample Pages (Dry-Run), test a 2025 → 2026 replacement, inspect the diff, and export the dry-run JSON.',
      safety: 'Server-side env var tokens only (zero browser storage). Zero live publish, schedule, or push-live endpoints exist anywhere in the app.',
      view: 'cms-bulk',
      keywords: ['cms', 'bulk editor', 'bulk edit', 'hubspot pages', 'site pages', 'landing pages', 'draft', 'staging', 'dry run', 'token', 'hubspot_token'],
    },
    {
      id: 'cms-bulk-seo',
      category: 'cms-bulk',
      title: 'CMS Bulk Mode 1: Update SEO Titles, Meta & Slugs',
      summary: 'Inline spreadsheet-style editing of page names, URL slugs, SEO titles (60-char counter), and meta descriptions (160-char counter).',
      why: 'Spots missing or over-length SEO metadata across an entire website and fixes them all in one batch draft update.',
      where: 'CMS Bulk Editor → SEO & Slugs tab.',
      how: [
        'Load pages and check the boxes next to pages you want to update.',
        'Edit Name, Slug, SEO Title, or Meta Description directly in the table cells—character counters turn red past 60 / 160 chars.',
        'Click Queue SEO & Slug Draft Updates to stage changes (automatic slug collision warnings appear before pushing).',
      ],
      example: 'Audit 20 service pages, shorten titles over 60 characters, fix a typo in two meta descriptions, and queue all edits as unpublished drafts.',
      view: 'cms-bulk',
      keywords: ['seo', 'meta description', 'html title', 'slug', 'url', 'character counter', 'collision', 'bulk seo', 'cms'],
    },
    {
      id: 'cms-bulk-replace',
      category: 'cms-bulk',
      title: 'CMS Bulk Mode 2: Find & Replace Inside Page Content',
      summary: 'Search and replace text across SEO titles, meta descriptions, page names, and discovered module/body fields with live before/after previews.',
      why: 'Perfect for annual year updates, phone number changes, rebrands, or updating email addresses across dozens of pages.',
      where: 'CMS Bulk Editor → Find & Replace tab.',
      how: [
        'Enter your Find text and Replace with text.',
        'Choose options (Case sensitive, Whole word) and pick scopes (SEO Title, Meta, Name, Module/Body Content).',
        'Click Preview Hits to inspect every exact before/after snippet before staging.',
        'Click Queue Find & Replace Drafts when satisfied.',
      ],
      example: 'Replace "2025" with "2026" across every selected landing page’s SEO Title, Meta Description, and Hero heading in seconds.',
      view: 'cms-bulk',
      keywords: ['find and replace', 'search replace', 'bulk replace', 'text replace', 'rebrand', 'year update', 'module content', 'cms'],
    },
    {
      id: 'cms-bulk-clone-create',
      category: 'cms-bulk',
      title: 'CMS Bulk Modes 3 & 4: Clone to Staging & Create from CSV/Excel',
      summary: 'Clone existing pages into unpublished staging copies with name/slug prefixes, or bulk-create new draft pages from an uploaded CSV/Excel sheet.',
      why: 'Launches campaign variants or multi-location landing pages cleanly without touching live URLs.',
      where: 'CMS Bulk Editor → Clone to Staging tab OR Create / Sheet tab.',
      how: [
        'Clone: Pick source pages, set Name Prefix/Suffix (e.g., "[STAGING] ") and Slug Prefix (e.g., "staging-"), then click Queue Staging Draft Clones.',
        'Create / Sheet: Enter a required HubSpot Base Template Path, click CSV Template to download a starter file, or Import CSV/XLSX using offline SheetJS.',
        'Edit any imported rows inline, then click Queue New Draft Pages (all created pages are forced into DRAFT state).',
      ],
      example: 'Import a 15-row Excel sheet of city landing pages, inspect every slug and meta description in the diff modal, and create all 15 drafts at once.',
      view: 'cms-bulk',
      keywords: ['clone', 'staging clone', 'duplicate page', 'create pages', 'csv', 'excel', 'xlsx', 'spreadsheet', 'template', 'bulk create', 'cms'],
    },
    {
      id: 'cms-bulk-modules-diff',
      category: 'cms-bulk',
      title: 'CMS Bulk Mode 5: Modules & Layout + Human Diff Review Gate',
      summary: 'Discover editable layoutSections dot-paths across selected pages, merge updates safely without wiping untouched modules, and approve via the diff gate.',
      why: 'Updates shared hero headings, CTA labels, or rich-text blocks safely while preserving every other module on each page.',
      where: 'CMS Bulk Editor → Modules & Layout tab → Review & Push Drafts button.',
      how: [
        'Open Modules & Layout and select a discovered field path from the dropdown (or enter a layoutSections.* dot-path manually).',
        'Enter the new value, inspect the side-by-side preview table, and click Queue Module Draft Updates.',
        'Click Review & Push Drafts to open the Human Diff Review Gate—review every red/green diff, check both boxes, and type CONFIRM or the client slug.',
        'After execution, click Download Rollback (.json) to keep a pre-edit snapshot of every modified field.',
      ],
      example: 'Change a hero CTA button across 12 campaign drafts from "Book Call" to "Book Free Audit" without disturbing testimonials or forms on any page.',
      safety: 'AI assistants cannot invoke CMS bulk edits or bypass the Human Diff Review Gate.',
      view: 'cms-bulk',
      keywords: ['module', 'layout', 'layoutsections', 'dot path', 'cta', 'diff gate', 'review', 'rollback', 'snapshot', 'push drafts', 'cms'],
    },

    // ================================================================
    // 7. AI ASSISTANT & AI AUDIT LOG
    // ================================================================
    {
      id: 'ai-assistant',
      category: 'ai-audit',
      title: 'Approval-First AI Task Assistant (Alt+A)',
      summary: 'Natural-language task planning assistant that reads your task metadata AND this entire User Manual by default—never executing changes without approval.',
      why: 'Helps you organize tasks quickly AND answers "where/how/why" questions about any feature inside the Command Center.',
      where: 'Top bar → Assistant button, bottom-right floating button, or press Alt+A.',
      how: [
        'Open the AI Assistant (Alt+A) and pick Scope: Current client or All clients.',
        'Ask either a task-planning request (e.g., "Create 2 launch QA tasks for acme-solar due Friday") OR a Help Guide question (e.g., "How do I clone CMS pages safely?").',
        'Review every reasoning step, guardrail notice, and before → after proposal diff.',
        'Approve or edit only the proposals you want—changes save strictly locally until you sync Google Sheets manually.',
      ],
      example: 'Ask "How do I recover my App Lock password?" or "Move stalled tasks for acme-solar to Revision"—the assistant answers using this User Manual and proposes safe task diffs.',
      safety: 'The AI Assistant has default access to this public Help Manual and task metadata only. It CANNOT access Tools, Custom Commands, Docs, Assets, Emails, secrets, Git push/pull, or CMS bulk edits.',
      shortcut: 'Alt+A',
      action: 'toggleAiDrawer',
      keywords: ['ai', 'assistant', 'alt+a', 'plan', 'create task ai', 'approval', 'guardrail', 'help guide ai', 'ask assistant', 'how to', 'prompt'],
    },
    {
      id: 'ai-audit-log',
      category: 'ai-audit',
      title: 'AI Audit Log (Human vs AI Transparency)',
      summary: 'Dedicated ledger separating every human action from every AI-suggested task change, complete with status-change reports and filters.',
      why: 'Gives you full accountability and an instant audit trail showing exactly what changed, when, why, and by whom.',
      where: 'Sidebar → AI Audit Log.',
      how: [
        'Open AI Audit Log to view chronological Human vs AI activity.',
        'Filter entries by actor (Human / AI), client, or action kind.',
        'Inspect AI status-change summaries and guardrail block records to verify workspace safety.',
      ],
      example: 'Checking who moved a client task to Done? Filter AI Audit Log by that client to see whether a human dragged it or approved an AI suggestion.',
      view: 'ai-audit',
      keywords: ['ai audit', 'audit log', 'transparency', 'human vs ai', 'history', 'activity log', 'who changed', 'compliance', 'status report'],
    },

    // ================================================================
    // 8. SMART CONTEXT SEARCH & KEYBOARD SHORTCUTS
    // ================================================================
    {
      id: 'search-context',
      category: 'search-shortcuts',
      title: 'Smart Context Search (Ctrl+K & Help Guide Search)',
      summary: 'Deep full-app search that understands plain-English context like "clients with urgent tasks", scans attached docs/files/emails, and shows matching Help Manual guides.',
      why: 'Finds anything—even a single word buried inside a document body, task blocker, file note, email summary, or manual step—in milliseconds.',
      where: 'Press Ctrl+K / Cmd+K (or click the top-bar magnifying glass icon). Also built right into the Help Guide tab.',
      how: [
        'Press Ctrl+K anywhere to open Global Quick Jump.',
        'Type keywords OR natural context like "clients with urgent tasks", "blocked", "unread emails", "acme-solar", or "cms clone".',
        'Click any highlighted result to jump straight to that task, doc body, file preview, email, client status, command, or Help Guide entry.',
        'Click inline secondary links (like attached files or source URLs) right inside a search result.',
      ],
      example: 'Type "urgent tasks" to see a grouped client summary ("Clients Matching Context") right above the exact urgent task cards, docs, and relevant manual instructions.',
      shortcut: 'Ctrl+K',
      action: 'openCmdPalette',
      keywords: ['search', 'ctrl+k', 'cmd+k', 'quick jump', 'context search', 'find', 'filter', 'doc search', 'client status', 'urgent tasks', 'keywords'],
    },
    {
      id: 'keyboard-shortcuts',
      category: 'search-shortcuts',
      title: 'Keyboard Shortcuts Cheat Sheet',
      summary: 'Speed through views, tasks, search, undo, and the AI Assistant without leaving the keyboard.',
      why: 'Cuts navigation clicks in half during busy client delivery sprints.',
      where: 'Top bar → Keyboard icon, or press ? anywhere (when not typing in a text box).',
      how: [
        'Press ? to open the complete keyboard shortcuts modal.',
        'Key shortcuts: Ctrl+K (Quick Jump Search), N (New Task), Alt+A (AI Assistant), Ctrl+Z (Undo), W (Waterfall Subtask Tree), Esc (Close modal/drawer).',
      ],
      example: 'Press Ctrl+K → type "acme" → Enter to switch clients, then press N to log a task immediately.',
      shortcut: '?',
      action: 'openShortcutsModal',
      keywords: ['shortcut', 'keyboard', 'hotkey', 'ctrl+k', 'alt+a', 'ctrl+z', 'keybinding', 'fast', 'tips'],
    },

    // ================================================================
    // 9. SECURITY, APP LOCK, BACKUPS, THEMES & SETTINGS
    // ================================================================
    {
      id: 'settings-sheets-sync',
      category: 'security-settings',
      title: 'Google Sheets Sync & Manual Backup Policy',
      summary: 'Link your Google Sheet for structured two-way backup while keeping every sync action strictly human-initiated.',
      why: 'Gives you durable cloud spreadsheets of tasks and clients without risking unintended background overwrites.',
      where: 'Sidebar Admin → Sync Tracker & Sheet; Sidebar → Settings & Rules.',
      how: [
        'Connect your Google account and configure your Sheet link in Settings & Rules.',
        'Click Sync Tracker & Sheet in the Admin sidebar whenever you want to push local changes.',
        'AI Assistant edits always remain local until you explicitly click Sync.',
      ],
      example: 'Finish a batch of task edits, review them on the board, and press Sync Tracker & Sheet once at end of day to update your master tracker.',
      safety: 'AI assistants never trigger Google Sheets sync automatically.',
      view: 'settings',
      keywords: ['google sheets', 'sync', 'sheet sync', 'tracker', 'backup', 'cloud', 'settings', 'manual sync', 'oauth'],
    },
    {
      id: 'security-app-lock',
      category: 'security-settings',
      title: 'App Lock, Forgot Password & Recovery Key',
      summary: 'Protect your workspace with a password/PIN lock screen while keeping critical task alerts visible—and recover access safely via your recovery key.',
      why: 'Keeps confidential client names, docs, and notes hidden when stepping away from your desk, without locking you out permanently if you forget your password.',
      where: 'Settings & Rules → Security Lock; Top bar → Lock icon (when enabled).',
      how: [
        'Open Settings & Rules and enable App Lock with a strong password or PIN.',
        'Immediately save your generated Recovery Key somewhere safe offline.',
        'Click the top-bar padlock icon to lock the workspace manually (or let idle auto-lock trigger).',
        'If you ever forget your password, click Forgot Password? on the lock screen, enter your Recovery Key, and set a new password right away.',
      ],
      example: 'Stepping away at a cafe? Click the padlock icon. Forgot the PIN next morning? Click Forgot Password → enter Recovery Key → set a fresh password.',
      view: 'settings',
      keywords: ['app lock', 'lock screen', 'password', 'pin', 'forgot password', 'recover password', 'recovery key', 'security', 'reset password', 'idle lock'],
    },
    {
      id: 'security-backups',
      category: 'security-settings',
      title: 'Encrypted Backups & Excel (.xlsx) Export/Import',
      summary: 'Download AES-encrypted backup files (.json / .hubbackup) or import/export tasks via Excel spreadsheets offline.',
      why: 'Protects your entire workspace against browser cache clears and enables seamless device transfers.',
      where: 'Settings & Rules → Backups & Data.',
      how: [
        'Open Settings & Rules → Backups & Data.',
        'Click Export Encrypted Backup, choose a strong passphrase, and save the file safely.',
        'To restore, select the backup file and enter the exact same passphrase.',
        'Use Excel (.xlsx/.csv) import/export to bulk move task rows between spreadsheets.',
      ],
      example: 'Moving to a new laptop? Export an encrypted backup, copy it to the new machine, import it, and restore every client, task, doc, and setting intact.',
      view: 'settings',
      keywords: ['backup', 'encrypted backup', 'export', 'import', 'restore', 'xlsx', 'excel', 'json', 'hubbackup', 'passphrase', 'data safety'],
    },
    {
      id: 'security-secret-guard',
      category: 'security-settings',
      title: 'Secret Guard & Client Data Protection',
      summary: 'Automatic built-in scanner that blocks API keys, private tokens, or passwords from being saved in tasks, docs, links, or AI prompts.',
      why: 'Prevents accidental credential leaks into browser storage, spreadsheets, documents, or AI model prompts.',
      where: 'Active automatically everywhere across tasks, docs, assets, quick links, and the AI Assistant.',
      how: [
        'Keep all real HubSpot tokens strictly inside server environment variables (Settings → Secrets).',
        'If Secret Guard detects a token-like pattern in any form or AI prompt, it blocks the save/send and explains what to remove.',
        'Click Rules inside the AI Assistant drawer anytime to review complete security boundaries.',
      ],
      example: 'Accidentally pasted a `pat-na1-...` HubSpot token into a task note? Secret Guard catches it immediately and prevents it from being saved or sent.',
      view: 'settings',
      keywords: ['secret guard', 'token', 'api key', 'security', 'credentials', 'leak', 'pat-na1', 'rules', 'privacy', 'protection'],
    },
    {
      id: 'vault-trash-archive',
      category: 'security-settings',
      title: 'Trash & Archive Recovery Vault (30-Day Safety Net)',
      summary: 'Safe holding area for archived or trashed tasks, documents, and client assets with one-click restore or permanent removal.',
      why: 'Ensures deleted client work is never lost immediately—giving you a 30-day undo buffer.',
      where: 'Sidebar → Trash & Archive.',
      how: [
        'When removing a task, doc, or asset, choose Archive (keeps indefinitely) or Hold to Trash (30-day retention).',
        'Open Trash & Archive to filter between Trash and Archive tabs, search items, or filter by type.',
        'Click Restore to bring any item straight back to its original client workspace.',
      ],
      example: 'Closed a project by mistake? Open Trash & Archive → Archive tab → filter by client → click Restore.',
      view: 'vault',
      keywords: ['trash', 'archive', 'vault', 'restore', 'delete', 'recover', '30 days', 'undo delete', 'removed'],
    },
    {
      id: 'settings-themes-modules',
      category: 'security-settings',
      title: 'Themes, Light/Dark Mode, Lite Mode & Workspace Modules',
      summary: 'Switch between 4 complete UI theme presets × Light/Dark mode, tweak colors/fonts, boost speed with Lite Mode, or toggle unused tabs completely off.',
      why: 'Personalizes comfort for long work sessions and keeps the interface distraction-free by unloading modules you don’t use.',
      where: 'Sidebar bottom → Theme dropdown, Light/Dark toggle, Custom Styling; Settings & Rules → Workspace Modules & Performance.',
      how: [
        'Pick Classic, Plum Editorial, Monday.com, or Nordic Ocean from the bottom-left theme menu—each supports both Light and Dark mode.',
        'Click Custom Styling to adjust accent hue, title/body font sizes, and custom colors.',
        'Enable Lite / Performance Mode to disable blur/shadows on slower machines.',
        'In Settings → Workspace Modules, turn off any tab (such as Flowchart or Demo Data) to remove it cleanly from the UI.',
      ],
      example: 'Prefer high contrast at night? Choose Nordic Ocean + Dark mode and enable Lite Mode for crisp, fast rendering.',
      view: 'settings',
      keywords: ['theme', 'dark mode', 'light mode', 'plum', 'monday', 'ocean', 'classic', 'lite mode', 'performance', 'styling', 'font', 'color', 'modules', 'toggle tab', 'customize'],
    },
    {
      id: 'cockpit-single-client',
      category: 'clients-git',
      title: 'Unified Client Cockpit (Isolated Single-Client Hub)',
      summary: 'One dedicated workspace view showing a single client’s tasks, urgent/blocked KPIs, emails, docs, assets, quick links, CMS Bulk shortcut, and Git panel with zero cross-client bleed.',
      why: 'Eliminates constant switching between Board, Inbox, Docs, Assets, and Git when focusing on one client at a time—and keeps copied briefs strictly isolated.',
      where: 'Sidebar → Core → Client Cockpit (also opens automatically when switching to a client workspace from the sidebar, and on mobile tabs as Cockpit).',
      how: [
        'Click Client Cockpit in the sidebar (or select a client from the Clients list).',
        'Use the top client dropdown to switch between single-client hubs cleanly.',
        'Click Open Tasks, Urgent / Blocked, Unread Emails, or Docs & Assets KPI tiles to filter or jump straight to that client’s items.',
        'Use the inline → Task button on recent emails to turn client messages into linked tasks without leaving the Cockpit.',
        'Click Copy Brief to copy a read-only summary containing strictly that single client’s tasks, blockers, and status (zero other clients or secrets).',
      ],
      example: 'Before a client call, open Client Cockpit → switch to acme-solar → review Urgent / Blocked tasks, latest email, and Git sync state → click Copy Brief for your call notes.',
      safety: 'Strictly isolated to one client slug at a time. All Git push/pull/revert and CMS draft operations still require explicit human consent.',
      view: 'cockpit',
      keywords: ['client cockpit', 'cockpit', 'single client', 'hub', 'isolated', 'read only', 'copy brief', 'client overview', 'all in one', 'client status', 'switch client'],
    },
    {
      id: 'nav-collapsible-sidebar',
      category: 'getting-started',
      title: 'Collapsible Sidebar Navigation Groups',
      summary: 'Organize the sidebar into 4 expandable sections (Core, HubSpot, Docs & Tools, Admin) so you keep every tool one click away without visual clutter.',
      why: 'Cuts down long scrolling in the left navigation while preserving 100% of views and tabs.',
      where: 'Left Sidebar → section headers (Core, HubSpot, Docs & Tools, Admin).',
      how: [
        'Click any section header in the left sidebar to collapse or expand its group.',
        'Your open/collapsed preferences save automatically in your browser.',
        'Navigating to a view via Ctrl+K, Help Guide, or a shortcut automatically expands the group containing that view.',
        'When the sidebar is collapsed to the compact icon rail, all icons remain visible and accessible.',
      ],
      example: 'Hide Admin and Docs & Tools while triaging daily tasks so Core and HubSpot stay front and center.',
      view: 'overview',
      keywords: ['sidebar', 'collapsible', 'collapse', 'expand', 'navigation', 'menu', 'groups', 'clutter', 'organize', 'tabs', 'icon rail'],
    },
    {
      id: 'email-one-click-task',
      category: 'emails-reports',
      title: '1-Click Email → Task Conversion (With Subtasks & Undo)',
      summary: 'Turn any synced client email into a linked task immediately—mapping urgency to priority, copying action items as subtasks, and preventing duplicate tasks.',
      why: 'Saves manual copy-pasting when triaging client requests from Email Activity or inside the Client Cockpit.',
      where: 'Email Activity cards → 1-Click → Task button; Client Cockpit → Recent Emails → → Task button.',
      how: [
        'Find a synced email in Email Activity or inside the Client Cockpit.',
        'Click 1-Click → Task (or → Task in the Cockpit) to create the task instantly with sender, summary, Gmail link, and up to 8 subtasks from detected action items.',
        'Use Edit & Add Task instead whenever you want to tweak the title, due date, or client before saving.',
        'Once linked, the button switches to Task Linked ✓ / Linked ✓ so clicking it opens the existing task instead of creating a duplicate.',
        'Made a mistake? Press Ctrl+Z immediately (or click Undo on the toast) to revert the task creation.',
      ],
      example: 'A client emails 3 urgent landing page edits. Click 1-Click → Task → a high-priority task appears with all 3 action items ready as subtasks.',
      view: 'activity',
      keywords: ['one-click email', '1-click', 'email to task', 'convert email', 'action items', 'subtasks', 'triage', 'linked task', 'duplicate', 'undo'],
    },
    {
      id: 'cms-bulk-saved-presets',
      category: 'cms-bulk',
      title: 'CMS Bulk Editor Saved Presets (Reusable Recipes)',
      summary: 'Save and reuse common Find & Replace, Clone, Create, or Module field configurations across clients—without storing tokens or auto-executing changes.',
      why: 'Speeds up repetitive HubSpot CMS updates (like annual copyright/year refreshes or staging draft prefixes) while keeping human diff review mandatory.',
      where: 'Sidebar → HubSpot → CMS Bulk Editor → Saved Presets bar above the mode editor.',
      how: [
        'Switch to Find & Replace, Clone, Create, or Modules mode and fill in the fields you want to reuse.',
        'Click + Save Preset in the Saved Presets bar, enter a clear name, and save (Secret Guard blocks any token-like strings).',
        'Later, click any saved preset button to load its configuration into the editor.',
        'Review the loaded fields, run Preview / Diff, and approve the Human Diff Review Gate manually before anything touches HubSpot.',
        'Click × next to a preset to delete it (with Ctrl+Z Undo support).',
      ],
      example: 'Load the built-in "Annual Year Refresh (2025 → 2026)" preset, preview affected SEO titles/meta descriptions/module fields, and queue only draft updates.',
      safety: 'Presets store field templates only—zero HubSpot tokens, zero client credentials, and they never auto-execute or publish live pages.',
      view: 'cms-bulk',
      keywords: ['cms preset', 'cms presets', 'saved presets', 'recipes', 'reusable', 'bulk edit preset', 'year refresh', 'staging prefix', 'draft only', 'template'],
    },
  ];

  // Compact token splitter for smart matching
  function tokenize(text) {
    return String(text || '')
      .toLowerCase()
      .replace(/[^a-z0-9+_-]+/g, ' ')
      .split(/\s+/)
      .filter((t) => t.length >= 2 && !['the', 'and', 'for', 'with', 'how', 'can', 'does', 'what', 'where', 'when', 'why', 'this', 'that', 'from', 'into', 'about', 'show', 'find', 'get', 'check', 'all', 'any', 'my', 'your', 'please', 'need', 'want', 'tell', 'give'].includes(t));
  }

  /**
   * Smart scored search over the User Manual entries.
   * Matches title, category, summary, keywords, why, where, how steps, example, and safety notes.
   */
  function search(query, opts = {}) {
    const category = opts.category || 'all';
    const raw = String(query || '').trim().toLowerCase();
    const tokens = tokenize(raw);
    const pool = category && category !== 'all'
      ? ENTRIES.filter((e) => e.category === category)
      : ENTRIES;

    if (!raw) {
      return pool.map((e) => ({ entry: e, score: 1, matchedFields: [] }));
    }

    const scored = [];
    for (const e of pool) {
      const titleLow = e.title.toLowerCase();
      const kwLow = (e.keywords || []).join(' ').toLowerCase();
      const sumLow = (e.summary || '').toLowerCase();
      const whyLow = (e.why || '').toLowerCase();
      const whereLow = (e.where || '').toLowerCase();
      const howLow = (e.how || []).join(' ').toLowerCase();
      const exLow = (e.example || '').toLowerCase();
      const safeLow = (e.safety || '').toLowerCase();
      const allLow = `${titleLow} ${kwLow} ${sumLow} ${whyLow} ${whereLow} ${howLow} ${exLow} ${safeLow} ${e.category}`;

      let score = 0;
      const matchedFields = new Set();

      // Exact phrase boost
      if (titleLow.includes(raw)) { score += 40; matchedFields.add('title'); }
      if (kwLow.includes(raw)) { score += 32; matchedFields.add('keywords'); }
      if (sumLow.includes(raw)) { score += 18; matchedFields.add('summary'); }
      if (whereLow.includes(raw)) { score += 12; matchedFields.add('where'); }
      if (howLow.includes(raw)) { score += 10; matchedFields.add('how'); }
      if (exLow.includes(raw)) { score += 8; matchedFields.add('example'); }
      if (whyLow.includes(raw)) { score += 8; matchedFields.add('why'); }
      if (safeLow.includes(raw)) { score += 8; matchedFields.add('safety'); }

      // Keyword token matching (supports partial prefix hits & context combinations)
      let tokenHits = 0;
      for (const tok of tokens) {
        let hit = false;
        if (titleLow.includes(tok)) { score += 12; matchedFields.add('title'); hit = true; }
        if (kwLow.includes(tok)) { score += 10; matchedFields.add('keywords'); hit = true; }
        if (sumLow.includes(tok)) { score += 6; matchedFields.add('summary'); hit = true; }
        if (whereLow.includes(tok)) { score += 5; matchedFields.add('where'); hit = true; }
        if (howLow.includes(tok)) { score += 4; matchedFields.add('how'); hit = true; }
        if (whyLow.includes(tok)) { score += 3; matchedFields.add('why'); hit = true; }
        if (exLow.includes(tok)) { score += 3; matchedFields.add('example'); hit = true; }
        if (safeLow.includes(tok)) { score += 3; matchedFields.add('safety'); hit = true; }
        if (hit) tokenHits++;
      }

      if (tokens.length > 0 && tokenHits === tokens.length) {
        score += 18;
      }

      // Context fallbacks: "status" / "client" / "how" / "safe"
      if (score === 0 && !allLow.includes(raw)) continue;
      if (score === 0) score = 2;

      scored.push({ entry: e, score, matchedFields: [...matchedFields] });
    }

    scored.sort((a, b) => b.score - a.score);
    return scored;
  }

  /**
   * Compact guide digest tailored for AI Assistant context (always available by default).
   * Never contains private workspace data, tokens, or secrets.
   */
  function buildAiContext(prompt) {
    const matched = search(prompt || '', { category: 'all' }).slice(0, 6).map((r) => r.entry);
    const catalog = ENTRIES.map((e) => `${e.title} [${e.where}]`).join('; ');
    const details = matched.map((e) => ({
      title: e.title,
      why: e.why,
      where: e.where,
      how: e.how,
      example: e.example,
      safety: e.safety || undefined,
      shortcut: e.shortcut || undefined,
    }));
    return {
      totalTopics: ENTRIES.length,
      catalog,
      relevantGuides: details,
    };
  }

  return {
    CATEGORIES,
    CONTEXT_SUGGESTIONS,
    ENTRIES,
    tokenize,
    search,
    buildAiContext,
  };
}));
