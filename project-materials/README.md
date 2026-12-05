# Health Agent

Health Agent is a local wellness prototype with a guest dashboard, a chat-based assessment, body pose tracking, a filterable instructor-led workout library, and skin and external-care guidance.

## Project files

| Path | Contents |
| --- | --- |
| [Health Agent Project Report.docx](Health%20Agent%20Project%20Report.docx) | Project objectives, implementation, validation status, and screenshots |
| [Health Agent Progress Draft.docx](Health%20Agent%20Progress%20Draft.docx) | Earlier progress draft |
| [Project Updates.html](Project%20Updates.html) | Change log organized by project request |
| [WALKTHROUGH.md](WALKTHROUGH.md) | macOS setup, a live demo checklist, and troubleshooting |
| [app/](app/) | FastAPI and browser source, Python dependencies, and three exercise videos |
| [screenshots/](screenshots/) | Screenshots captured from the running guest dashboard, scan panel, and workout demo |

Start the app using the walkthrough. The bundle uses port 8002 so it can run alongside an existing instance. It creates its own SQLite database in the app folder on first launch. The package contains source, videos, and sample screenshots. Profiles created during a guest demo live in server memory.

## Desktop sync

The working project is `~/Health-agent-_nutritional-diet`. Save code there and save draft, report, walkthrough, and screenshot updates in its `project-materials/` folder. A macOS LaunchAgent checks for changes every minute while you are logged in. You can also run `./sync-desktop.py` from the working project to copy updates immediately.

The Desktop entry opens the synced project folder in your home directory. It preserves a Desktop copy if its modification date is newer than the source and leaves extra Desktop files in place. Keep ongoing edits in the working project if you want them carried into future copies.
