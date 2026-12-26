# Outlook Planner: Codex starter

This is the dashboard source based on v2027.1.3, with a synthetic action plan and no exported Outlook tasks, attachments or database. It is a starting point for a private repository, not a hosted release.

## Run the demo locally

Requires Python 3.11+. From this directory run `python app.py`, then open http://127.0.0.1:8400. On Windows, `Start_Dashboard.cmd` also opens the browser. The test `python -m unittest discover -s tests` exercises the server and its action-status persistence.

## Plan a Windows migration

Stop the current dashboard and make a private backup first using its built-in backup and a separate copy of the action plan JSON and any original message exports. Keep your data directory, quarterly plan, and source message files **outside** the checkout. Test with a copy of your data before switching the launcher. The code does not include or migrate private data automatically.

Example, using placeholders for your separate data locations:

```text
python app.py --data "C:\PrivateDashboard\data" --plan "C:\PrivateDashboard\quarter_plan.json" --plan-owner "Your exact action-plan owner label" --source-dir "C:\PrivateDashboard\source_exports" --open-browser
```

Retain existing IDs so status entries still match. Switch only after confirming counts, statuses and attachment access. Classic Outlook requires a Windows session with the appropriate mailbox or PST available; it is not provided by a cloud checkout. Do not point two running copies at the same working dataset.

## Hosting boundary

The server is loopback-only. It has no account authentication and must not be exposed directly. A private browser deployment needs login, authorization covering all API and attachment routes, persistent storage and a tested data migration. Use a fake dataset until access controls have been verified. The private-title switch is display behavior, not access control. GitHub stores the reviewed source, not the Outlook archive, action plan, or operational database. GitHub Pages does not run this Python server.
