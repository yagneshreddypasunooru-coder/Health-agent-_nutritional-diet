const panel = document.getElementById('body-scan');
const camera = document.getElementById('scan-camera');
const capture = document.getElementById('scan-capture');
const track = document.getElementById('scan-track');
const movement = document.getElementById('scan-movement');
const workout = document.getElementById('scan-workout');
const exercises = document.getElementById('scan-exercises');
const clear = document.getElementById('scan-clear');
const photo = document.getElementById('scan-photo');
const video = document.getElementById('scan-video');
const preview = document.getElementById('scan-preview');
const status = document.getElementById('scan-status');
const context = preview.getContext('2d');
let stream;
let operation = 0;
let model;
let timer;
let tracking = false;
const movements = [
  {
    name: 'knee bend', joints: [[23, 25, 27], [24, 26, 28]],
    exercise: 'Chair sit-to-stand', video: 'sit-to-stand',
    instructions: 'Use a stable chair. Lean slightly forward, stand up, then sit down slowly.',
  },
  {
    name: 'arm raise', joints: [[23, 11, 13], [24, 12, 14]],
    exercise: 'Unweighted side arm raise', video: 'arm-raise',
    instructions: 'With relaxed shoulders, raise your arms out to the sides toward shoulder height, then lower slowly.',
  },
  {
    name: 'elbow bend', joints: [[11, 13, 15], [12, 14, 16]],
    exercise: 'Biceps curl', video: 'curl',
    instructions: 'Keep your elbows by your sides. Bend and lower slowly. Start without weights.',
  },
];

function getModel() {
  const packageUrl = 'https://cdn.jsdelivr.net/npm/@mediapipe/tasks-vision@0.10.22-rc.20250304';
  const modelUrl = 'https://storage.googleapis.com/mediapipe-models/pose_landmarker/pose_landmarker_lite/float16/1/pose_landmarker_lite.task';
  if (!model) {
    model = (async () => {
      const { FilesetResolver, PoseLandmarker } = await import(packageUrl + '/vision_bundle.mjs');
      const files = await FilesetResolver.forVisionTasks(packageUrl + '/wasm');
      const detector = await PoseLandmarker.createFromOptions(files, {
        baseOptions: { modelAssetPath: modelUrl, delegate: 'CPU' },
        runningMode: 'IMAGE',
        numPoses: 1,
      });
      return { detector, connections: PoseLandmarker.POSE_CONNECTIONS };
    })().catch(error => {
      model = undefined;
      throw error;
    });
  }
  return model;
}

function stopCamera() {
  clearInterval(timer);
  tracking = false;
  track.disabled = true;
  track.textContent = 'Track movement';
  stream?.getTracks().forEach(track => track.stop());
  stream = undefined;
  video.srcObject = null;
  video.hidden = true;
  capture.disabled = true;
  camera.textContent = 'Start camera';
}

function publishScan(detail) {
  document.dispatchEvent(new CustomEvent('health-agent:scan', {detail}));
}

function resetScan(keepResult = false) {
  if (!keepResult) publishScan(null);
  operation += 1;
  stopCamera();
  photo.value = '';
  preview.width = 1;
  preview.height = 1;
  preview.hidden = true;
  status.textContent = '';
  movement.textContent = '';
  exercises.replaceChildren();
  workout.textContent = 'Track movement to get suggestions for the exercises you demonstrate.';
  clear.disabled = true;
  return operation;
}

function drawFrame(source, width, height) {
  const scale = Math.min(1, 1280 / Math.max(width, height));
  preview.width = Math.max(1, Math.round(width * scale));
  preview.height = Math.max(1, Math.round(height * scale));
  context.drawImage(source, 0, 0, preview.width, preview.height);
  preview.hidden = false;
}

function visible(point) {
  return point && point.visibility >= 0.5
    && point.x >= 0 && point.x <= 1 && point.y >= 0 && point.y <= 1;
}

function drawLandmarks(points, connections) {
  context.strokeStyle = '#5ef0ab';
  context.fillStyle = '#fff';
  context.lineWidth = Math.max(2, preview.width / 240);
  for (const { start, end } of connections) {
    if (!visible(points[start]) || !visible(points[end])) continue;
    context.beginPath();
    context.moveTo(points[start].x * preview.width, points[start].y * preview.height);
    context.lineTo(points[end].x * preview.width, points[end].y * preview.height);
    context.stroke();
  }
  for (const point of points.filter(visible)) {
    context.beginPath();
    context.arc(point.x * preview.width, point.y * preview.height, context.lineWidth, 0, 2 * Math.PI);
    context.fill();
    context.stroke();
  }
}

function jointAngle(points, joints) {
  const [first, center, last] = joints.map(index => points[index]);
  if (![first, center, last].every(visible)) return null;
  const angleFromCenter = point => Math.atan2(
    (point.y - center.y) * preview.height,
    (point.x - center.x) * preview.width,
  );
  const difference = angleFromCenter(first) - angleFromCenter(last);
  return Math.acos(Math.cos(difference)) * 180 / Math.PI;
}

function exerciseDemo(item) {
  const card = document.createElement('li');
  const title = document.createElement('strong');
  const video = document.createElement('video');
  const instructions = document.createElement('p');
  title.textContent = item.exercise;
  video.controls = true;
  video.preload = 'metadata';
  video.playsInline = true;
  video.src = '/workout-videos/' + item.video + '.mp4';
  video.setAttribute('aria-label', item.exercise + ' demonstration');
  instructions.textContent = item.instructions;
  card.append(title, video, instructions);
  return card;
}

function showWorkout(observations) {
  const detected = observations.filter(item => item.detected);
  publishScan({type: 'movement', exercises: detected.map(item => ({
    title: item.exercise,
    video: item.video,
  }))});
  workout.textContent = detected.length
    ? 'Start with an easy warm-up, then try one set of 6–8 comfortable reps. Stop if an exercise causes pain.'
    : 'No guided movement was confirmed. Try again with your shoulders, hips, wrists and ankles in view.';
  for (const item of detected) {
    if (exercises.querySelector('[data-exercise="' + item.video + '"]')) continue;
    const card = exerciseDemo(item);
    card.dataset.exercise = item.video;
    exercises.append(card);
  }
}

document.getElementById('scan-demo-library').append(...movements.map(exerciseDemo));

const skinObservation = document.getElementById('skin-observation');
const skinGuidance = document.getElementById('skin-guidance');
const skinMessages = {
  yes: 'Make an appointment with a board-certified dermatologist to have the spot examined.',
  unsure: 'Compare the spot with the AAD guide below. If it looks different from other spots or you remain concerned, ask a dermatologist to examine it.',
  no: 'Continue regular skin self-checks. If you later notice a new, unusual or changing spot, arrange a skin exam.',
};
skinObservation.addEventListener('change', () => {
  skinGuidance.textContent = skinMessages[skinObservation.value] ?? '';
});

track.addEventListener('click', async () => {
  if (!stream) return;
  if (tracking) {
    operation += 1;
    stopCamera();
    status.textContent = 'Movement session finished.';
    return;
  }
  const id = ++operation;
  tracking = true;
  track.textContent = 'Finish tracking';
  capture.disabled = true;
  status.textContent = 'Loading movement tracker…';
  const observations = movements.map(item => ({
    ...item,
    detected: false,
    sides: item.joints.map(() => ({ baseline: null, frames: 0 })),
  }));
  try {
    const { detector, connections } = await getModel();
    if (id !== operation) return;
    status.textContent = 'Face the camera, stand still briefly, then try a shallow knee bend, arm raise and elbow bend one at a time.';
    timer = setInterval(() => {
      try {
        if (video.readyState < 2) return;
        drawFrame(video, video.videoWidth, video.videoHeight);
        video.hidden = true;
        const points = detector.detect(preview).landmarks[0] ?? [];
        drawLandmarks(points, connections);
        for (const item of observations) {
          if (item.detected) continue;
          for (const [index, joints] of item.joints.entries()) {
            const side = item.sides[index];
            const angle = jointAngle(points, joints);
            if (angle === null) {
              side.baseline = null;
              side.frames = 0;
              continue;
            }
            side.baseline ??= angle;
            side.frames = Math.abs(angle - side.baseline) >= 25 ? side.frames + 1 : 0;
            if (side.frames >= 3) item.detected = true;
          }
        }
        const detected = observations.filter(item => item.detected).map(item => item.name);
        const summary = detected.length ? 'Seen: ' + detected.join(', ') : 'Watching for movement…';
        if (movement.textContent !== summary) {
          movement.textContent = summary;
          showWorkout(observations);
        }
      } catch {
        stopCamera();
        status.textContent = 'Movement tracking stopped. Restart the camera to try again.';
      }
    }, 160);
  } catch {
    if (id !== operation) return;
    stopCamera();
    status.textContent = 'The pose model could not load. Check your internet connection and try again.';
  }
});

async function scan(id) {
  status.textContent = 'Analyzing pose…';
  try {
    const { detector, connections } = await getModel();
    if (id !== operation) return;
    const points = detector.detect(preview).landmarks[0] ?? [];
    if (!points.some(visible)) {
      status.textContent = 'No clear pose found. Try a brighter full-body photo.';
      return;
    }
    drawLandmarks(points, connections);
    const fullPose = [0, 11, 12, 23, 24, 27, 28].every(index => visible(points[index]));
    publishScan({type: 'photo', fullPose});
    status.textContent = fullPose
      ? 'Pose detected. The overlay shows your estimated joint locations.'
      : 'Partial pose detected. Move back or retake the photo with your whole body in view.';
  } catch {
    if (id === operation) {
      status.textContent = 'The pose model could not run. Check your internet connection and try again.';
    }
  }
}

camera.addEventListener('click', async () => {
  if (stream || camera.textContent === 'Cancel camera') {
    resetScan();
    return;
  }

  const id = resetScan();
  clear.disabled = false;
  camera.textContent = 'Cancel camera';
  status.textContent = 'Waiting for camera access…';
  try {
    if (!navigator.mediaDevices?.getUserMedia) {
      stopCamera();
      status.textContent = 'Camera access requires HTTPS or localhost. You can choose a photo instead.';
      return;
    }
    const requested = await navigator.mediaDevices.getUserMedia({
      video: { facingMode: 'user' },
      audio: false,
    });
    if (id !== operation) {
      requested.getTracks().forEach(track => track.stop());
      return;
    }
    stream = requested;
    video.hidden = false;
    video.srcObject = stream;
    await video.play();
    if (id !== operation) return;
    capture.disabled = false;
    track.disabled = false;
    camera.textContent = 'Stop camera';
    status.textContent = 'Step back until your whole body is visible, then capture a pose or track movement.';
  } catch {
    if (id !== operation) return;
    stopCamera();
    status.textContent = 'Camera unavailable. Check browser permissions or choose a photo.';
  }
});

capture.addEventListener('click', () => {
  if (!video.videoWidth || !video.videoHeight) return;
  const id = ++operation;
  drawFrame(video, video.videoWidth, video.videoHeight);
  stopCamera();
  void scan(id);
});

photo.addEventListener('change', async () => {
  const file = photo.files[0];
  if (!file) return;
  const id = resetScan();
  clear.disabled = false;
  status.textContent = 'Opening photo…';
  let bitmap;
  try {
    bitmap = await createImageBitmap(file);
    if (id !== operation) return;
    drawFrame(bitmap, bitmap.width, bitmap.height);
    void scan(id);
  } catch {
    if (id === operation) status.textContent = 'This photo could not be opened. Try a JPEG or PNG.';
  } finally {
    bitmap?.close();
  }
});

clear.addEventListener('click', () => resetScan());
panel.addEventListener('toggle', () => {
  if (!panel.open) resetScan(true);
});
window.addEventListener('pagehide', () => resetScan());

const form = document.getElementById('scan-bmi');
const height = document.getElementById('scan-height');
const weight = document.getElementById('scan-weight');
const result = document.getElementById('scan-bmi-result');
form.addEventListener('input', () => { result.textContent = ''; });
form.addEventListener('submit', event => {
  event.preventDefault();
  const bmi = weight.valueAsNumber / (height.valueAsNumber / 100) ** 2;
  result.textContent = Number.isFinite(bmi) && bmi > 0
    ? 'BMI: ' + bmi.toFixed(1) + ' kg/m²'
    : 'Enter a valid height and weight.';
});
