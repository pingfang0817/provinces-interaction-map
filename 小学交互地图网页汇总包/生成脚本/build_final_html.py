from openpyxl import load_workbook
from pathlib import Path
import json

XLSX = Path(r"D:\personal desktop\近五年全国各省小学在校生人数及老师人数.xlsx")
OUT = Path(r"C:\Users\南雲\Doubao\chats\2026-12-21\new-chat\小学在校生人数交互地图.html")

wb = load_workbook(XLSX, data_only=True)
ws = wb["小学生人数"]
years = [2020, 2021, 2022, 2023, 2024]

def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("%", "").replace("−", "-").replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None

full_names = {
    "北京": "北京市", "天津": "天津市", "上海": "上海市", "重庆": "重庆市",
    "内蒙古": "内蒙古自治区", "广西": "广西壮族自治区", "西藏": "西藏自治区",
    "宁夏": "宁夏回族自治区", "新疆": "新疆维吾尔自治区",
    "香港": "香港特别行政区", "澳门": "澳门特别行政区",
}

layout = {
    "黑龙江": [10, 1], "吉林": [10, 2], "辽宁": [9, 3], "内蒙古": [7, 2],
    "北京": [8, 3], "天津": [9, 4], "河北": [8, 4], "山西": [7, 4], "陕西": [6, 4],
    "宁夏": [4, 3], "甘肃": [3, 3], "青海": [2, 4], "新疆": [1, 3], "西藏": [1, 5],
    "四川": [3, 5], "重庆": [4, 5], "湖北": [6, 5], "河南": [7, 5], "山东": [9, 5],
    "云南": [3, 6], "贵州": [4, 6], "湖南": [6, 6], "江西": [7, 6],
    "安徽": [8, 6], "江苏": [9, 6], "上海": [10, 6],
    "广西": [4, 7], "广东": [6, 7], "福建": [8, 7], "浙江": [9, 7],
    "海南": [4, 8],
}
no_data = {"澳门": [5, 8], "香港": [6, 8], "台湾": [9, 8]}

provinces = {}
for r in range(3, ws.max_row + 1):
    name = ws.cell(r, 1).value
    if not name:
        continue
    name = str(name).strip()
    if name in {"地区", "全国合计"}:
        continue
    students = [num(ws.cell(r, c).value) for c in range(2, 7)]
    staff = [num(ws.cell(r, c).value) for c in range(9, 14)]
    ratios = [num(ws.cell(r, c).value) for c in range(16, 21)]
    if not all(students) or name not in layout:
        continue
    provinces[name] = {
        "full": full_names.get(name, f"{name}省"),
        "students": students,
        "staff": staff,
        "ratios": ratios,
    }

data = {
    "years": years,
    "layout": layout,
    "noData": no_data,
    "provinces": provinces,
}

html = r'''<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>近五年我国各省小学在校生人数变化</title>
<style>
  :root {
    --ink: #203029;
    --muted: #68736e;
    --line: #dedbd2;
    --bg: #fbfaf6;
    --base: #d9e4e1;
    --green-dark: #2f6b52;
    --green-light: #a9d0bd;
    --orange-light: #f1b178;
    --orange-dark: #d86f2e;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  html, body { min-height: 100%; }
  body {
    min-width: 1180px;
    background: var(--bg);
    color: var(--ink);
    font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", sans-serif;
  }
  button { font-family: inherit; }
  .app {
    min-height: 100vh;
    display: grid;
    grid-template-columns: minmax(700px, 1.55fr) 1px minmax(420px, 1fr);
    column-gap: clamp(20px, 2.2vw, 32px);
    row-gap: 0;
    padding: clamp(28px, 3vw, 38px) clamp(32px, 3.4vw, 48px) 92px;
  }
  .left { min-width: 0; display: flex; flex-direction: column; }
  .page-title {
    font-size: clamp(28px, 2.4vw, 34px);
    line-height: 1.25;
    font-weight: 800;
    letter-spacing: 1px;
    color: #182820;
    margin: 0 0 18px 2px;
  }
  .legend {
    min-height: 44px;
    display: flex;
    align-items: center;
    flex-wrap: wrap;
    gap: 12px 22px;
    font-size: 16px;
    color: #26362f;
  }
  .legend-caption { font-size: 15px; font-weight: 700; white-space: nowrap; }
  .lg { display: inline-flex; align-items: center; gap: 8px; white-space: nowrap; }
  .sw { width: 22px; height: 22px; border-radius: 3px; display: inline-block; }
  .sw.base { background: var(--base); }
  .sw.dgreen { background: var(--green-dark); }
  .sw.lgreen { background: var(--green-light); }
  .sw.lorange { background: var(--orange-light); }
  .sw.dorange { background: var(--orange-dark); }

  .map-stage {
    position: relative;
    flex: 1;
    display: flex;
    align-items: center;
    justify-content: center;
    min-height: 500px;
    padding: 6px 0;
  }
  .grid {
    width: min(100%, 860px);
    aspect-ratio: 828 / 580;
    display: grid;
    grid-template-columns: repeat(10, 1fr);
    grid-template-rows: repeat(8, 1fr);
    gap: clamp(7px, 0.85vw, 12px);
  }
  .tile {
    border: 0;
    border-radius: 7px;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    line-height: 1.22;
    box-shadow: inset 0 0 0 1px rgba(30, 45, 38, .06);
    cursor: pointer;
    transition: transform .16s ease, box-shadow .16s ease, filter .16s ease;
  }
  .tile:hover { transform: translateY(-2px) scale(1.025); filter: brightness(.985); }
  .tile:focus-visible { outline: 3px solid #17231e; outline-offset: 2px; }
  .prov { font-size: clamp(12px, .95vw, 15px); font-weight: 650; letter-spacing: .5px; }
  .num { font-size: clamp(11px, .88vw, 14px); margin-top: 4px; font-weight: 500; white-space: nowrap; }
  .tile.exact .num { font-size: clamp(8.5px, .68vw, 10.5px); letter-spacing: -.2px; margin-top: 5px; }
  .num.small { font-size: 12px; color: #77807c; }
  .tile.base { background: var(--base); color: #24352e; }
  .tile.dgreen { background: var(--green-dark); color: #fff; }
  .tile.lgreen { background: var(--green-light); color: #20332b; }
  .tile.lorange { background: var(--orange-light); color: #2c241b; }
  .tile.dorange { background: var(--orange-dark); color: #fff; }
  .tile.nodata { background: #e8e8e3; color: #737b77; box-shadow: none; cursor: default; }
  .tile.nodata:hover { transform: none; filter: none; }
  .tile.selected {
    outline: 4px solid #17231e;
    outline-offset: 2px;
    transform: scale(1.055);
    z-index: 2;
    box-shadow: 0 8px 18px rgba(0,0,0,.16);
  }
  .map-flash {
    position: absolute;
    inset: 8px;
    background: #000;
    opacity: 0;
    pointer-events: none;
    border-radius: 14px;
  }
  .map-flash.play { animation: mapFlash .38s ease-out; }
  @keyframes mapFlash {
    0% { opacity: .30; }
    100% { opacity: 0; }
  }

  .slider-wrap { width: min(100%, 860px); margin: 0 auto; padding: 14px 24px 0; }
  input[type="range"] {
    --pct: 0%;
    -webkit-appearance: none;
    appearance: none;
    width: 100%;
    height: 5px;
    border-radius: 3px;
    outline: none;
    background: linear-gradient(to right, var(--green-dark) 0, var(--green-dark) var(--pct), #d8d6cf var(--pct), #d8d6cf 100%);
    cursor: pointer;
  }
  input[type="range"]::-webkit-slider-thumb {
    -webkit-appearance: none;
    appearance: none;
    width: 22px;
    height: 22px;
    border-radius: 50%;
    background: #203029;
    border: 4px solid var(--bg);
    box-shadow: 0 0 0 1.5px #203029;
  }
  input[type="range"]::-moz-range-thumb {
    width: 16px;
    height: 16px;
    border-radius: 50%;
    background: #203029;
    border: 4px solid var(--bg);
    box-shadow: 0 0 0 1.5px #203029;
  }
  .ticks { display: flex; justify-content: space-between; margin-top: 13px; font-size: 15px; color: #7a827e; }
  .tick.active { color: #203029; font-weight: 700; }

  .divider { width: 1px; background: #d8d5cc; margin: 8px 0; }
  .right { min-width: 0; padding: 8px 0 0 8px; }
  h2 {
    font-size: clamp(22px, 1.75vw, 25px);
    line-height: 1.35;
    font-weight: 800;
    margin-bottom: 24px;
    letter-spacing: .3px;
  }
  .empty-hint { margin-top: 270px; text-align: center; color: #9aa29e; font-size: 17px; letter-spacing: 1px; }
  h3 { font-size: 20px; font-weight: 700; margin: 34px 0 14px; }
  table { width: 100%; border-collapse: collapse; font-size: 16px; }
  .detail-table th {
    text-align: left;
    font-size: 15px;
    color: #26362f;
    font-weight: 700;
    padding: 0 8px 12px;
    border-bottom: 1.5px solid #26362f;
  }
  .detail-table th span { font-size: 12px; font-weight: 500; color: var(--muted); }
  .detail-table td { padding: 13px 8px; border-bottom: 1px solid var(--line); color: #26362f; }
  .detail-table tr.current td { font-weight: 800; border-bottom: 1.5px solid #26362f; }
  .num-cell { text-align: right; font-variant-numeric: tabular-nums; }
  .detail-table th:nth-child(n+2) { text-align: right; }
  .extreme-table th { background: #f0eee7; font-size: 15px; padding: 11px 10px; text-align: left; }
  .extreme-table th:nth-child(3), .extreme-table td:nth-child(3) { text-align: right; }
  .extreme-table td { padding: 12px 10px; border-bottom: 1px solid var(--line); }
  .extreme-table tr td:first-child { font-weight: 700; }

  .source-note {
    position: fixed;
    right: clamp(24px, 3.4vw, 48px);
    bottom: 20px;
    text-align: right;
    color: #737b77;
    font-size: 12px;
    line-height: 1.7;
    background: rgba(251, 250, 246, .94);
    padding: 6px 0 6px 18px;
    pointer-events: none;
  }
</style>
</head>
<body>
<div class="app">
  <section class="left">
    <h1 class="page-title">近五年我国各省小学在校生人数变化</h1>
    <div id="legend" class="legend"></div>
    <div class="map-stage">
      <div id="mapGrid" class="grid"></div>
      <div id="mapFlash" class="map-flash"></div>
    </div>
    <div class="slider-wrap">
      <input id="yearSlider" type="range" min="2020" max="2024" step="1" value="2020" aria-label="选择年份">
      <div id="ticks" class="ticks"></div>
    </div>
  </section>
  <div class="divider"></div>
  <aside id="detail" class="right" aria-live="polite"></aside>
</div>
<div class="source-note">
  数据来源：中华人民共和国教育部《教育统计数据》<br>
  数据说明：教职工指含专任教师、行政人员、教辅人员、工勤人员及其他人员
</div>

<script>
const DATA = __DATA__;
const years = DATA.years;
const grid = document.getElementById("mapGrid");
const legend = document.getElementById("legend");
const detail = document.getElementById("detail");
const slider = document.getElementById("yearSlider");
const ticks = document.getElementById("ticks");
const flash = document.getElementById("mapFlash");

let currentYear = 2020;
let selectedProvince = null;

function median(values) {
  const sorted = values.slice().sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

const yoyValues = [];
Object.values(DATA.provinces).forEach(p => {
  for (let i = 1; i < years.length; i++) {
    yoyValues.push((p.students[i] - p.students[i - 1]) / p.students[i - 1] * 100);
  }
});
const negMedian = Math.abs(median(yoyValues.filter(v => v < 0)));
const posMedian = median(yoyValues.filter(v => v > 0));
const negCut = Math.round(negMedian * 10) / 10;
const posCut = Math.round(posMedian * 10) / 10;

function formatPerson(value) {
  return Math.round(value).toLocaleString("en-US");
}

function yoyOf(name, yearIndex) {
  const p = DATA.provinces[name];
  return (p.students[yearIndex] - p.students[yearIndex - 1]) / p.students[yearIndex - 1] * 100;
}

function changeClass(value) {
  const shown = Math.round(value * 10) / 10;
  if (value < 0) return Math.abs(shown) >= negCut ? "dgreen" : "lgreen";
  return shown >= posCut ? "dorange" : "lorange";
}

function changeText(value) {
  if (Math.abs(value) < 0.05) return "持平";
  if (value >= 0) return `增加${value.toFixed(1)}%`;
  return `减少${Math.abs(value).toFixed(1)}%`;
}

function buildMap() {
  Object.entries(DATA.layout).forEach(([name, pos]) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "tile";
    btn.dataset.province = name;
    btn.style.gridColumn = pos[0];
    btn.style.gridRow = pos[1];
    btn.setAttribute("aria-label", name);
    btn.innerHTML = `<span class="prov">${name}</span><span class="num"></span>`;
    btn.addEventListener("click", () => {
      selectedProvince = name;
      updateMap();
      updateDetail();
    });
    grid.appendChild(btn);
  });

  Object.entries(DATA.noData).forEach(([name, pos]) => {
    const div = document.createElement("div");
    div.className = "tile nodata";
    div.style.gridColumn = pos[0];
    div.style.gridRow = pos[1];
    div.innerHTML = `<span class="prov">${name}</span><span class="num small">无数据</span>`;
    grid.appendChild(div);
  });
}

function updateLegend() {
  if (currentYear === 2020) {
    legend.innerHTML = `<span class="lg"><i class="sw base"></i>2020年在校生人数（人）</span>`;
    return;
  }
  legend.innerHTML = `
    <span class="legend-caption">该年份小学在校生人数相较上一年变化</span>
    <span class="lg"><i class="sw dgreen"></i>减少 ≥ ${negCut.toFixed(1)}%</span>
    <span class="lg"><i class="sw lgreen"></i>减少 &lt; ${negCut.toFixed(1)}%</span>
    <span class="lg"><i class="sw lorange"></i>增加 &lt; ${posCut.toFixed(1)}%</span>
    <span class="lg"><i class="sw dorange"></i>增加 ≥ ${posCut.toFixed(1)}%</span>
  `;
}

function updateMap() {
  const yearIndex = years.indexOf(currentYear);
  document.querySelectorAll(".tile[data-province]").forEach(tile => {
    const name = tile.dataset.province;
    const numEl = tile.querySelector(".num");
    tile.classList.remove("base", "exact", "dgreen", "lgreen", "lorange", "dorange", "selected");

    if (currentYear === 2020) {
      tile.classList.add("base", "exact");
      numEl.textContent = formatPerson(DATA.provinces[name].students[0]);
    } else {
      const value = yoyOf(name, yearIndex);
      tile.classList.add(changeClass(value));
      numEl.textContent = changeText(value);
    }

    if (selectedProvince === name) tile.classList.add("selected");
  });
}

function getExtremes(yearIndex) {
  const rows = Object.keys(DATA.layout).map(name => ({
    name,
    ratio: DATA.provinces[name].ratios[yearIndex]
  }));
  let max = rows[0];
  let min = rows[0];
  rows.forEach(row => {
    if (row.ratio > max.ratio) max = row;
    if (row.ratio < min.ratio) min = row;
  });
  return { max, min };
}

function updateDetail() {
  if (!selectedProvince) {
    detail.innerHTML = `<div class="empty-hint">点击省份查看明细</div>`;
    return;
  }

  const p = DATA.provinces[selectedProvince];
  const yearIndex = years.indexOf(currentYear);
  let tableRows = "";
  for (let i = 0; i <= yearIndex; i++) {
    tableRows += `
      <tr class="${i === yearIndex ? "current" : ""}">
        <td>${years[i]}</td>
        <td class="num-cell">${formatPerson(p.students[i])}</td>
        <td class="num-cell">${formatPerson(p.staff[i])}</td>
        <td class="num-cell">${p.ratios[i].toFixed(2)}</td>
      </tr>`;
  }

  const extremes = getExtremes(yearIndex);
  detail.innerHTML = `
    <h2>${p.full}小学在校生人数</h2>
    <table class="detail-table">
      <thead>
        <tr>
          <th>年份</th>
          <th>在校生<br><span>人</span></th>
          <th>教职工人数<br><span>人</span></th>
          <th>生师比</th>
        </tr>
      </thead>
      <tbody>${tableRows}</tbody>
    </table>
    <h3>${currentYear}年生师比差异最大的省份</h3>
    <table class="extreme-table">
      <thead>
        <tr><th>类型</th><th>省份</th><th>生师比</th></tr>
      </thead>
      <tbody>
        <tr><td>最高</td><td>${extremes.max.name}</td><td class="num-cell">${extremes.max.ratio.toFixed(2)}</td></tr>
        <tr><td>最低</td><td>${extremes.min.name}</td><td class="num-cell">${extremes.min.ratio.toFixed(2)}</td></tr>
      </tbody>
    </table>
  `;
}

function updateSlider() {
  const pct = (currentYear - 2020) / 4 * 100;
  slider.value = currentYear;
  slider.style.setProperty("--pct", `${pct}%`);
  ticks.innerHTML = years.map(y =>
    `<span class="tick ${y <= currentYear ? "active" : ""}">${y}</span>`
  ).join("");
}

function flashMap() {
  flash.classList.remove("play");
  void flash.offsetWidth;
  flash.classList.add("play");
}

function updateAll(animate) {
  updateLegend();
  updateMap();
  updateDetail();
  updateSlider();
  if (animate) flashMap();
}

slider.addEventListener("input", () => {
  const nextYear = Number(slider.value);
  if (nextYear === currentYear) return;
  currentYear = nextYear;
  updateAll(true);
});

buildMap();
updateAll(false);
</script>
</body>
</html>
'''

html = html.replace("__DATA__", json.dumps(data, ensure_ascii=False))
OUT.write_text(html, encoding="utf-8")
print(OUT)
print("provinces", len(provinces))
print("negCut", round(abs(__import__("statistics").median([
    (p["students"][i] - p["students"][i-1]) / p["students"][i-1] * 100
    for p in provinces.values() for i in range(1, 5)
    if (p["students"][i] - p["students"][i-1]) / p["students"][i-1] * 100 < 0
])), 1))
print("posCut", round(__import__("statistics").median([
    (p["students"][i] - p["students"][i-1]) / p["students"][i-1] * 100
    for p in provinces.values() for i in range(1, 5)
    if (p["students"][i] - p["students"][i-1]) / p["students"][i-1] * 100 > 0
]), 1))
