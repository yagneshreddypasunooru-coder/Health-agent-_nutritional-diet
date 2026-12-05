# Health Agent walkthrough

## 1. Start the project on macOS

Open Terminal. Use Python 3.10 or later and a current Chrome browser. The first setup downloads Python packages. The first scan also downloads the MediaPipe runtime and pose model.

```bash
cd "$HOME/Desktop/Health Agent Project/app"
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
HEALTH_AGENT_DB_PATH="$PWD/health_agent_users.db" python -m uvicorn health_agent:app --host 127.0.0.1 --port 8002
```

Open [127.0.0.1:8002](http://127.0.0.1:8002/). The dashboard opens in guest mode. To save an instructor default, use **Create account or sign in**, then choose a gender during registration. The library starts with women or men instructors for the corresponding selection. Other responses start with **Any instructor**. You can change the filter any time. Keep Terminal open while using the app. Press **Control+C** to stop the server.

The basic chat uses built-in rules and needs no API key. The optional LangGraph and OpenAI integration uses `requirements-ai.txt` and reads `OPENAI_API_KEY` from the environment. With the integration enabled, eligible chat messages and their profile context can be sent to OpenAI. Camera frames and uploaded photos are processed in the browser.

## 2. Walk through the dashboard

1. **Guest dashboard.** Open **Body scan, BMI and fitness**.
2. **BMI example.** Enter **175 cm** and **70 kg** and select **Calculate BMI**. The expected result is **22.9 kg/m²**. These are sample measurements.
3. **Photo scan.** Choose a well-lit, full-body JPEG or PNG with one person in frame. Look for the joint overlay and scan status.
4. **Camera scan.** Select **Start camera**, allow access, and step back so your head, shoulders, hips, wrists, and ankles fit in the frame. Select **Track movement**, stand still briefly, then try one shallow knee bend, side arm raise, or elbow bend at a time. Select **Finish tracking** to stop the camera and review the suggestions.
5. **Workout video.** Play a matching exercise demo in the scan results. You can also open **Browse all exercise demos** and play chair sit-to-stand, side arm raises, or biceps curls without a scan.
6. **Skin and external care.** Select a sample response in **Skin self-check** to see its guidance. Review the external-care checklist for skin, scalp, feet and nails, teeth and gums, and eye protection. Skin guidance uses your observations.
7. **Meal plan, workout plan, and report.** To demonstrate chat with sample data, enter `age 25, male, 175 cm, 70 kg, activity moderate, goal maintain`. Then try `analyze`, `mealplan`, and `workout`. Use **Download report** after completing the assessment to export a Word report.

## 3. Check WHOOP recovery

Select **Recovery check-in**. Enter the Recovery percentage from your WHOOP app, plus any Sleep Performance, Strain, HRV, and resting heart rate readings you want to see together. You can also choose a recent `physiological_cycles.csv` from a WHOOP data export. Enter your usual workout duration, preferred activity, and diet preference. Select **Generate daily plan**. The plan includes a duration and effort suggestion, an instructor-video link when available, and example meals. Track movement to add matching technique demos to eligible plans. Readings and scans stay in the current page. Live WHOOP sync requires a developer app, an approved callback URI, and OAuth consent.

## 4. Choose a full workout

Open **Workout video library** on the dashboard and choose **Strength**, **Cardio**, **Pilates**, **Yoga**, **Dance**, **Cycling**, or **Mobility**. Each card lists the equipment and links to the instructor’s original session. Use **Play here** when offered, or **Open instructor video** to watch at the source. The library works without a scan. For a strength and cardio mix, try a strength session on one day and a walk, ride, or low-impact cardio session on another.

## 5. Troubleshoot a demo

| Symptom | Check |
| --- | --- |
| The page won’t open | Confirm Uvicorn is running and open the port shown in Terminal. If 8002 is occupied, choose another free port. |
| Camera access fails | Use localhost or 127.0.0.1. Check the browser’s camera permission and macOS **Privacy & Security → Camera** settings, then try again. |
| The pose model won’t load | Check your internet connection. The browser needs access to jsDelivr and Google Cloud Storage for the initial model download. |
| Only part of the pose is detected | Improve lighting, move back, and keep one person in frame with joints visible. |
| No exercise is suggested | Start from a still pose. Move through one exercise slowly and hold the changed position briefly so several frames capture it. |
| A guest session expired after a restart | Refresh the page and start the assessment again with a new guest session. |

The exercise demos and meal ideas provide general wellness education. The pose scan estimates joint locations and the skin section is a self-check. The project report records the current verification status.

Open **Project updates** from the dashboard or open **Project Updates.html** in the Desktop project folder to see what changed for each project request.
