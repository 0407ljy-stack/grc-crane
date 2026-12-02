# grc-crane<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>GRC크레인</title>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
:root {
--bg: #121417;
--card: #1d2127;
--text: #f3f4f6;
--muted: #9ca3af;
--accent: #f59e0b;
--border: #2f3540;
}
body.skin-light {
--bg: #f3f4f6;
--card: #ffffff;
--text: #111827;
--muted: #4b5563;
--accent: #2563eb;
--border: #d1d5db;
}
body.skin-crane {
--bg: #18150c;
--card: #262011;
--text: #fef9c3;
--muted: #d4b45c;
--accent: #eab308;
--border: #4d3f17;
}
* { box-sizing: border-box; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }
body { margin: 0; background: var(--bg); color: var(--text); padding: 14px; }
header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 14px; }
h1 { margin: 0; font-size: 1.35rem; color: var(--accent); }
.panel { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 12px; margin-bottom: 12px; }
.row { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
input, select, button {
background: var(--bg); color: var(--text); border: 1px solid var(--border);
border-radius: 8px; padding: 8px 10px; font-size: 0.9rem;
}
button { background: var(--accent); color: #111827; font-weight: 700; border: none; cursor: pointer; }
.summary { display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr)); gap: 8px; margin-top: 10px; }
.stat { background: var(--bg); border: 1px solid var(--border); border-radius: 8px; padding: 8px; }
.stat small { color: var(--muted); display: block; }
.stat strong { font-size: 1rem; }
.calendar { display: grid; grid-template-columns: repeat(7, 1fr); gap: 6px; margin-top: 10px; }
.dow { text-align: center; font-size: 0.78rem; color: var(--muted); padding: 4px 0; }
.day {
background: var(--bg); border: 1px solid var(--border); border-radius: 8px;
min-height: 76px; padding: 5px; display: flex; flex-direction: column; justify-content: space-between;
cursor: pointer; font-size: 0.78rem;
}
.day.empty { background: transparent; border-color: transparent; cursor: default; }
.day-top { display: flex; justify-content: space-between; gap: 2px; }
.day-hours { color: var(--accent); font-weight: 700; }
.day-amt { font-size: 0.72rem; word-break: break-all; }
.modal-backdrop {
position: fixed; inset: 0; background: rgba(0,0,0,0.65);
display: none; align-items: center; justify-content: center; padding: 16px;
}
.modal { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px; width: 100%; max-width: 360px; }
</style>
</head>
<body>
<header>
<h1>GRC크레인</h1>
<div class="row">
<select id="skinSelect" onchange="changeSkin()">
<option value="dark">스킨 1: 다크</option>
<option value="light">스킨 2: 라이트</option>
<option value="crane">스킨 3: 크레인 옐로우</option>
</select>
<button onclick="exportExcel()">명세표 엑셀 다운로드</button>
</div>
</header>

<section class="panel">
<div class="row">
<label>월대(원): <input type="number" id="monthlyRate" value="6000000" step="10000" style="width:120px" onchange="recalcAll()"></label>
<label>기준시간:
<select id="baseHours" onchange="recalcAll()">
<option value="200">200시간</option>
<option value="225">225시간</option>
<option value="250">250시간</option>
</select>
</label>
<label>날씨 지역:
<select id="regionSelect" onchange="changeRegion()">
<option value="37.1498,127.0772,오산">오산</option>
<option value="37.5665,126.9780,서울">서울</option>
<option value="35.1796,129.0756,부산">부산</option>
<option value="35.8714,128.6014,대구">대구</option>
<option value="37.4563,126.7052,인천">인천</option>
</select>
</label>
</div>

<div class="summary">
<div class="stat"><small>시간당 단가</small><strong id="hourlyRate">0원</strong></div>
<div class="stat"><small>월 누적 시간</small><strong id="totalHours">0시간</strong></div>
<div class="stat"><small>월 누적 금액</small><strong id="totalAmount">0원</strong></div>
</div>
</section>

<section class="panel">
<div class="row" style="justify-content: space-between;">
<button onclick="changeMonth(-1)">◀ 이전달</button>
<strong id="monthLabel"></strong>
<button onclick="changeMonth(1)">다음달 ▶</button>
</div>
<div class="calendar" id="calendarGrid"></div>
</section>

<div class="modal-backdrop" id="dayModal">
<div class="modal">
<h3 id="modalTitle" style="margin-top:0;"></h3>
<p id="modalWeather" style="color:var(--muted); font-size:0.9rem;"></p>
<label style="display:block; margin-bottom:10px;">
근무 시간(시간):
<input type="number" id="modalHours" step="0.5" min="0" style="width:100%; margin-top:4px;">
</label>
<div class="row" style="justify-content:flex-end;">
<button onclick="closeModal()" style="background:var(--border); color:var(--text);">취소</button>
<button onclick="saveDayHours()">저장</button>
</div>
</div>
</div>

<script>
const state = {
year: new Date().getFullYear(),
month: new Date().getMonth(),
selectedKey: null,
hoursByDate: JSON.parse(localStorage.getItem('grc_hours') || '{}'),
weatherByDate: {}
};

function init() {
const savedSkin = localStorage.getItem('grc_skin') || 'dark';
document.getElementById('skinSelect').value = savedSkin;
applySkin(savedSkin);

const savedRate = localStorage.getItem('grc_rate');
const savedBase = localStorage.getItem('grc_base');
const savedRegion = localStorage.getItem('grc_region');
if (savedRate) document.getElementById('monthlyRate').value = savedRate;
if (savedBase) document.getElementById('baseHours').value = savedBase;
if (savedRegion) document.getElementById('regionSelect').value = savedRegion;

fetchWeather();
renderCalendar();
recalcAll();
}

function applySkin(skin) {
document.body.className = skin === 'dark' ? '' : skin-${skin}`;
}

function changeSkin() {
const skin = document.getElementById('skinSelect').value;
localStorage.setItem('grc_skin', skin);
applySkin(skin);
}

function changeRegion() {
localStorage.setItem('grc_region', document.getElementById('regionSelect').value);
fetchWeather();
}

async function fetchWeather() {
const [lat, lon] = document.getElementById('regionSelect').value.split(',');
try {
const res = await fetch(https://api.open-meteo.com/v1/forecast?latitude=${lat}&longitude={label} {Math.round(data.daily.temperature_2m_max[idx])}°`;
});
}
renderCalendar();
} catch (e) {
console.warn('날씨 조회 실패', e);
}
}

function getHourlyRate() {
const rate = Number(document.getElementById('monthlyRate').value) || 0;
const base = Number(document.getElementById('baseHours').value) || 200;
return rate / base;
}

function recalcAll() {
localStorage.setItem('grc_rate', document.getElementById('monthlyRate').value);
localStorage.setItem('grc_base', document.getElementById('baseHours').value);

const hourly = getHourlyRate();
document.getElementById('hourlyRate').textContent = ${Math.round(hourly).toLocaleString()}원`;

let sumHours = 0;
const prefix = ``${state.year}-${String(state.month + 1).padStart(2, '0')}-;
Object.entries(state.hoursByDate).forEach(([k, h]) => {
if (k.startsWith(prefix)) sumHours += Number(h) || 0;
});

const sumAmt = Math.round(sumHours * hourly);
document.getElementById('totalHours').textContent = ``${sumHours}시간; document.getElementById('totalAmount').textContent =${sumAmt.toLocaleString()}원;
renderCalendar();
}

function changeMonth(delta) {
const d = new Date(state.year, state.month + delta, 1);
state.year = d.getFullYear();
state.month = d.getMonth();
renderCalendar();
recalcAll();
}

function renderCalendar() {
const grid = document.getElementById('calendarGrid');
document.getElementById('monthLabel').textContent = ``${state.year}년 ${state.month + 1}월;
grid.innerHTML = '';

['일','월','화','수','목','금','토'].forEach(w => {
const el = document.createElement('div');
el.className = 'dow';
el.textContent = w;
grid.appendChild(el);
});

const firstDay = new Date(state.year, state.month, 1).getDay();
const lastDate = new Date(state.year, state.month + 1, 0).getDate();
const hourly = getHourlyRate();

for (let i = 0; i < firstDay; i++) {
const empty = document.createElement('div');
empty.className = 'day empty';
grid.appendChild(empty);
}

for (let day = 1; day <= lastDate; day++) {
const key = ``${state.year}-{String(day).padStart(2, '0')}`;
const h = Number(state.hoursByDate[key]) || 0;
const amt = Math.round(h * hourly);
const wText = state.weatherByDate[key] || '';

const cell = document.createElement('div');
cell.className = 'day';
cell.onclick = () => openModal(key, day);
cell.innerHTML = &lt;div class="day-top"&gt;&lt;span&gt;${day}</span><span class="day-hours">${h ? h + 'h' : ''}&lt;/span&gt;&lt;/div&gt; &lt;div style="color:var(--muted);font-size:0.68rem;"&gt;${wText}</div>
<div class="day-amt">${amt ? amt.toLocaleString() + '원' : ''}&lt;/div&gt;;
grid.appendChild(cell);
}
}

function openModal(key, day) {
state.selectedKey = key;
document.getElementById('modalTitle').textContent = ${state.year}년 ${state.month + 1}월 ${day}일; document.getElementById('modalWeather').textContent =날씨: ${state.weatherByDate[key] || '정보 없음'};
document.getElementById('modalHours').value = state.hoursByDate[key] || '';
document.getElementById('dayModal').style.display = 'flex';
}

function closeModal() {
document.getElementById('dayModal').style.display = 'none';
}

function saveDayHours() {
const val = parseFloat(document.getElementById('modalHours').value);
if (!isNaN(val) && val > 0) {
state.hoursByDate[state.selectedKey] = val;
} else {
delete state.hoursByDate[state.selectedKey];
}
localStorage.setItem('grc_hours', JSON.stringify(state.hoursByDate));
closeModal();
recalcAll();
}

function exportExcel() {
const hourly = Math.round(getHourlyRate());
const lastDate = new Date(state.year, state.month + 1, 0).getDate();
const regionName = document.getElementById('regionSelect').selectedOptions[0].text;
const rows = [];

for (let day = 1; day <= lastDate; day++) {
const key = ${state.year}-${String(state.month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
const h = Number(state.hoursByDate[key]) || 0;
const amt = Math.round(h * hourly);
rows.push({
'일자': key,
'지역': regionName,
'날씨': state.weatherByDate[key] || '',
'근무시간': h,
'시간당단가(원)': hourly,
'금액(원)': amt
});
}

const ws = XLSX.utils.json_to_sheet(rows);
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, 'GRC크레인_명세표');
XLSX.writeFile(wb, GRC크레인_명세표_${state.year}_${String(state.month + 1).padStart(2, '0')}.xlsx`);
}

init();
</script>
</body>
</html>
