# Health Agent

Health Agent is a local wellness prototype that combines a WHOOP-informed daily plan with browser-based pose scanning, BMI calculation, fitness videos, and chat-based nutrition guidance.

The daily planner accepts manual readings or a recent WHOOP physiological cycles CSV. It uses Recovery, self-reported readiness, and usual workout duration to suggest an effort and session length. Google MediaPipe Pose Landmarker Lite estimates body landmarks for movement-based exercise demos. The planner offers meal examples based on food preferences.

## Run locally

Use Python 3.10 or later. From the repository root:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
HEALTH_AGENT_DB_PATH="$PWD/health_agent_users.db" python -m uvicorn health_agent:app --host 127.0.0.1 --port 8001
```

Open [the dashboard](http://127.0.0.1:8001/) and use guest mode or create an account. The first pose scan downloads the MediaPipe runtime and model. Full instructor-led videos open from their publishers.

## Project materials

- [Walkthrough](project-materials/WALKTHROUGH.md)
- [Project report](project-materials/Health%20Agent%20Project%20Report.docx)
- [Project updates](project-materials/Project%20Updates.html)
- [WHOOP integration report](project-materials/whoop-review/WHOOP%20Integration%20Project%20Report.docx)
- [Screenshots](project-materials/screenshots)

The prototype processes camera images and imported WHOOP CSV files in the browser. Live WHOOP API access is proposed in the integration report. The optional chat enhancement uses the packages in `requirements-ai.txt`.
