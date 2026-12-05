const form = document.getElementById('recovery-form');
const result = document.getElementById('recovery-result');
const importFile = document.getElementById('whoop-csv');
const importStatus = document.getElementById('whoop-import-status');
const workoutLink = document.getElementById('recovery-workouts');
const chosenInstructor = document.getElementById('workout-instructor');
let scanSummary = null;
let activePlan;
let importAttempt = 0;

const zones = [
  {minimum: 67, id: 'high', label: 'Green', guidance: 'Choose a familiar session at your normal effort if you feel well.'},
  {minimum: 34, id: 'moderate', label: 'Yellow', guidance: 'Consider a shorter session at an easy or conversational pace.'},
  {minimum: 0, id: 'low', label: 'Red', guidance: 'Consider rest or a short, gentle mobility session if you feel well.'},
];

const meals = {
  mixed: ['Breakfast: oatmeal, plain yogurt and berries.', 'Lunch: a chicken or lentil bowl with brown rice and greens.', 'Dinner: salmon or tofu with quinoa and roasted vegetables.'],
  vegetarian: ['Breakfast: plain yogurt, oats and berries.', 'Lunch: a lentil and brown rice bowl with greens.', 'Dinner: tofu, quinoa and roasted vegetables.'],
  vegan: ['Breakfast: oatmeal with fortified soy milk, berries and walnuts.', 'Lunch: a chickpea and brown rice bowl with greens.', 'Dinner: tofu with quinoa and roasted vegetables.'],
};

const csvHeaders = {
  recovery: ['recoveryscore', 'recoveryscorepct', 'recovery'],
  sleep: ['sleepperformance', 'sleepperformancepct', 'sleepperformancepercentage'],
  strain: ['daystrain', 'strain'],
  hrv: ['heartratevariabilityms', 'heartratevariability', 'hrvms', 'hrv'],
  resting: ['restingheartratebpm', 'restingheartrate', 'rhr'],
  date: ['sleeponset', 'cyclestarttime', 'cyclestart', 'date'],
};

function readCsv(text) {
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];
    if (character === '"') {
      if (quoted && text[index + 1] === '"') {
        field += '"';
        index += 1;
      } else {
        quoted = !quoted;
      }
    } else if (!quoted && (character === ',' || character === '\r' || character === '\n')) {
      row.push(field.trim());
      field = '';
      if (character !== ',') {
        if (row.some(Boolean)) rows.push(row);
        row = [];
        if (character === '\r' && text[index + 1] === '\n') index += 1;
      }
    } else {
      field += character;
    }
  }
  if (quoted) throw new Error('The CSV contains an unfinished quoted field.');
  row.push(field.trim());
  if (row.some(Boolean)) rows.push(row);
  return rows;
}

function getReading(row, index) {
  const cell = row[index]?.trim();
  return cell ? Number(cell.replace(/%$/, '')) : NaN;
}

function getDate(row, index) {
  const text = row[index]?.trim();
  if (!text) return NaN;
  return Date.parse(text.replace(/^(\d{4}-\d{2}-\d{2}) /, '$1T') + (/^\d{4}-\d{2}-\d{2}$/.test(text) ? 'T00:00:00' : ''));
}

async function importWhoop(event) {
  const file = event.target.files[0];
  if (!file) return;
  const attempt = ++importAttempt;
  try {
    if (file.size > 5_000_000) throw new Error('Choose a physiological cycles CSV smaller than 5 MB.');
    const text = await file.text();
    if (attempt !== importAttempt) return;
    const [header = [], ...rows] = readCsv(text);
    const columns = header.map(name => name.toLowerCase().replace(/[^a-z0-9]/g, ''));
    const indexes = Object.fromEntries(Object.entries(csvHeaders).map(([key, aliases]) =>
      [key, aliases.map(alias => columns.indexOf(alias)).find(index => index >= 0) ?? -1]));
    if (indexes.recovery < 0 || indexes.date < 0) {
      throw new Error('Choose the physiological_cycles.csv file from your WHOOP export.');
    }
    const latest = rows.reduce((newest, row) => {
      const score = getReading(row, indexes.recovery);
      const date = getDate(row, indexes.date);
      if (!Number.isFinite(date) || score < 0 || score > 100 || !Number.isFinite(score)) return newest;
      return !newest || date > newest.date ? {row, date} : newest;
    }, null);
    if (!latest) throw new Error('No dated Recovery score was found in this file.');
    const age = Date.now() - latest.date;
    if (age > 48 * 60 * 60 * 1000 || age < -12 * 60 * 60 * 1000) {
      throw new Error('The latest scored cycle is outside the last 48 hours. Enter today’s readings from the WHOOP app.');
    }
    for (const field of ['recovery', 'sleep', 'strain', 'hrv', 'resting']) {
      const value = getReading(latest.row, indexes[field]);
      const input = form.elements[field];
      input.value = Number.isFinite(value) ? String(value) : '';
      if (input.validity.stepMismatch) {
        const step = Number(input.step);
        input.value = String(Number((Math.round(value / step) * step).toFixed(1)));
      }
      if (!input.validity.valid) input.value = '';
    }
    activePlan = undefined;
    result.hidden = true;
    const date = new Intl.DateTimeFormat(undefined, {dateStyle: 'medium'}).format(latest.date);
    importStatus.textContent = 'Imported the latest scored WHOOP cycle (' + date + '). Review the readings before generating your plan.';
  } catch (error) {
    if (attempt === importAttempt) importStatus.textContent = error.message;
  }
}
importFile.addEventListener('change', importWhoop);

function renderScan() {
  const note = document.getElementById('plan-scan-status');
  const demos = document.getElementById('plan-demos');
  demos.replaceChildren();
  if (!scanSummary) {
    note.textContent = 'Scan or track movement to add technique demos.';
  } else if (scanSummary.type === 'photo') {
    note.textContent = scanSummary.fullPose
      ? 'Full pose captured. Track a movement to add a matching exercise demo.'
      : 'Partial pose captured. Try again with your full body in view.';
  } else if (!scanSummary.exercises.length) {
    note.textContent = 'Track a knee bend, arm raise, or elbow bend to add a matching demo.';
  } else if (activePlan?.zone !== 'high' || activePlan?.rest) {
    note.textContent = 'Movement captured. Your recovery plan emphasizes rest or easy activity today.';
  } else {
    note.textContent = 'These form demos match movements detected during your scan.';
    for (const exercise of scanSummary.exercises) {
      const item = document.createElement('li');
      const video = document.createElement('video');
      video.src = '/workout-videos/' + exercise.video + '.mp4';
      video.controls = true;
      video.preload = 'metadata';
      video.setAttribute('aria-label', exercise.title + ' demonstration');
      item.append(exercise.title, video);
      demos.append(item);
    }
  }
}

function renderVideo() {
  const link = document.getElementById('plan-video');
  if (!activePlan || activePlan.rest) {
    link.hidden = true;
    workoutLink.hidden = true;
    return;
  }
  const {category, zone} = activePlan;
  const candidates = [...document.querySelectorAll('[data-workout-kind]')].filter(card =>
    card.dataset.workoutKind === category
    && (chosenInstructor.value === 'all' || chosenInstructor.value === card.dataset.instructor));
  const preferred = zone === 'moderate' ? candidates.find(card =>
    card.querySelector('h3').textContent === 'Low-intensity cardio') : null;
  const card = preferred || candidates[0];
  link.hidden = !card;
  if (card) {
    link.href = card.querySelector('a').href;
    link.textContent = 'Watch ' + card.querySelector('h3').textContent;
  }
  workoutLink.hidden = false;
  workoutLink.textContent = 'Browse ' + category.toLowerCase() + ' videos';
}

document.addEventListener('health-agent:scan', event => {
  scanSummary = event.detail;
  if (activePlan) renderScan();
});
chosenInstructor.addEventListener('change', renderVideo);
workoutLink.addEventListener('click', () => {
  if (activePlan) selectWorkoutCategory(activePlan.category);
});

form.addEventListener('submit', event => {
  event.preventDefault();
  const values = new FormData(form);
  const recovery = form.elements.recovery.valueAsNumber;
  const usual = form.elements.minutes.valueAsNumber;
  const zone = zones.find(option => recovery >= option.minimum && recovery <= 100);
  if (!zone || !Number.isFinite(usual) || usual < 1 || usual > 180) return;

  const rest = values.has('unwell');
  const activity = values.get('activity');
  const category = zone.id === 'low' ? 'Mobility'
    : zone.id === 'moderate' ? (['Mobility', 'Yoga'].includes(activity) ? activity : 'Cardio')
    : activity === 'Auto' ? 'Strength' : activity;
  const duration = zone.id === 'high' ? usual
    : zone.id === 'moderate' ? Math.max(1, Math.floor(usual / 2))
    : Math.min(usual, 10);
  activePlan = {zone: zone.id, category, rest};
  result.dataset.zone = zone.id;
  document.getElementById('recovery-status').textContent = recovery + '% · ' + zone.label + ' recovery';
  document.getElementById('recovery-guidance').textContent = rest
    ? 'Take a rest day if you feel unwell or exercise causes pain.'
    : zone.guidance;
  const readings = [
    ['sleep', 'Sleep Performance ', '%'], ['strain', 'Strain ', ''],
    ['hrv', 'HRV ', ' ms'], ['resting', 'Resting heart rate ', ' bpm'],
  ].filter(([field]) => values.get(field) !== '')
    .map(([field, label, unit]) => label + values.get(field) + unit);
  const summary = document.getElementById('recovery-readings');
  summary.textContent = readings.join(' · ');
  summary.hidden = !readings.length;
  document.getElementById('plan-duration').textContent = rest
    ? 'Rest day · 0 workout minutes'
    : (zone.id === 'low' ? 'Up to ' : 'About ') + duration + ' min · ' + category;
  document.getElementById('plan-effort').textContent = rest
    ? 'Resume activity when you feel well enough.'
    : zone.id === 'low' ? 'Gentle effort is optional. Rest is also an option.'
    : 'Include an easy warm-up and cool-down. Pause the video when you reach your planned time.';
  const menu = document.getElementById('plan-meals');
  menu.replaceChildren(...meals[values.get('diet')].map(meal => {
    const item = document.createElement('li');
    item.textContent = meal;
    return item;
  }));
  document.getElementById('plan-fueling').textContent = rest || zone.id === 'low'
    ? 'Keep regular meals and drink water throughout the day.'
    : 'Drink water around your workout. If hungry, try a fruit and yogurt or soy yogurt snack.';
  renderVideo();
  renderScan();
  result.hidden = false;
});

form.addEventListener('input', () => {
  activePlan = undefined;
  result.hidden = true;
});
form.addEventListener('reset', () => {
  importAttempt += 1;
  importStatus.textContent = '';
  activePlan = undefined;
  result.hidden = true;
});
