<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
<meta name="apple-mobile-web-app-capable" content="yes">
<title>Календарь соревнований 2027</title>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
  :root {
    --bg: #f4f6f9; --card: #ffffff; --text: #1e293b; --muted: #64748b; --border: #e2e8f0;
    --pls: #d97706; --pls-bg: #fef3c7;
    --mo: #2563eb; --mo-bg: #dbeafe;
    --rus: #059669; --rus-bg: #d1fae5;
    --int: #7c3aed; --int-bg: #ede9fe;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
    background: var(--bg); color: var(--text); line-height: 1.4; padding-bottom: 40px;
    -webkit-tap-highlight-color: transparent;
  }
  header {
    position: sticky; top: 0; z-index: 10;
    background: rgba(255, 255, 255, 0.96);
    backdrop-filter: blur(8px); -webkit-backdrop-filter: blur(8px);
    border-bottom: 1px solid var(--border); padding: 8px 12px;
    box-shadow: 0 2px 10px rgba(0,0,0,0.04);
  }
  .header-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; gap: 6px; flex-wrap: wrap; }
  h1 { font-size: 1rem; font-weight: 700; }
  .header-actions { display: flex; align-items: center; gap: 5px; flex-wrap: wrap; }
  .counter { font-size: 0.76rem; font-weight: 600; background: #e2e8f0; padding: 3px 8px; border-radius: 999px; white-space: nowrap; }
  .export-btn {
    border: none; background: #10b981; color: #fff; font-size: 0.74rem; font-weight: 700;
    padding: 5px 9px; border-radius: 999px; cursor: pointer; white-space: nowrap;
  }
  .export-btn:active { background: #059669; }
  .export-btn.cal { background: #2563eb; }
  .export-btn.cal:active { background: #1d4ed8; }
  .export-btn:disabled { background: #cbd5e1; color: #64748b; cursor: default; }
  .filter-row {
    display: flex; gap: 5px; overflow-x: auto; padding-bottom: 4px; margin-bottom: 4px;
    -webkit-overflow-scrolling: touch; scrollbar-width: none;
  }
  .filter-row::-webkit-scrollbar { display: none; }
  .filter-btn {
    border: 1px solid var(--border); background: #fff; color: var(--muted);
    padding: 4px 9px; border-radius: 999px; font-size: 0.74rem; font-weight: 600;
    cursor: pointer; white-space: nowrap; flex-shrink: 0;
  }
  .filter-btn.active { background: var(--text); color: #fff; border-color: var(--text); }
  .filter-btn.month-active { background: #0f172a; color: #fff; border-color: #0f172a; }
  .reset-btn { border: none; background: transparent; color: #ef4444; font-size: 0.74rem; font-weight: 600; cursor: pointer; padding: 4px 6px; margin-left: auto; flex-shrink: 0; }
  main { max-width: 760px; margin: 0 auto; padding: 10px 12px; }
  .month-title { font-size: 0.82rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--muted); font-weight: 700; margin: 14px 4px 8px; }
  .month-title:first-child { margin-top: 4px; }
  .event-card {
    display: flex; align-items: flex-start; gap: 11px; background: var(--card);
    border: 1px solid var(--border); border-radius: 12px; padding: 10px 11px;
    margin-bottom: 8px; cursor: pointer; user-select: none; -webkit-user-select: none;
  }
  .event-card.checked { opacity: 0.55; background: #f8fafc; }
  .event-card.checked .event-title { text-decoration: line-through; }
  .event-card.past { background: #eef2f7; border-color: #dbe2ea; opacity: 0.72; }
  .event-card.past .event-title { text-decoration: line-through; color: var(--muted); }
  .event-card.past .event-date, .event-card.past .event-details, .event-card.past .event-location { color: #94a3b8; }
  .event-card.today { border-color: #f59e0b; background: #fffbeb; box-shadow: 0 0 0 2px rgba(245, 158, 11, 0.15); }
  .checkbox {
    width: 20px; height: 20px; min-width: 20px; border: 2px solid #cbd5e1; border-radius: 6px;
    margin-top: 1px; display: flex; align-items: center; justify-content: center; background: #fff;
  }
  .event-card.checked .checkbox { background: #10b981; border-color: #10b981; }
  .checkbox svg { width: 14px; height: 14px; stroke: #fff; stroke-width: 3; fill: none; opacity: 0; transform: scale(0.5); transition: all 0.15s; }
  .event-card.checked .checkbox svg { opacity: 1; transform: scale(1); }
  .event-content { flex: 1; min-width: 0; }
  .event-meta { display: flex; flex-wrap: wrap; align-items: center; gap: 5px; margin-bottom: 3px; font-size: 0.76rem; }
  .event-date { font-weight: 700; color: var(--text); }
  .badge { font-size: 0.64rem; font-weight: 700; padding: 1.5px 5px; border-radius: 5px; text-transform: uppercase; }
  .badge-pls { background: var(--pls-bg); color: var(--pls); }
  .badge-mo { background: var(--mo-bg); color: var(--mo); }
  .badge-rus { background: var(--rus-bg); color: var(--rus); }
  .badge-int { background: var(--int-bg); color: var(--int); }
  .badge-past { background: #e2e8f0; color: #64748b; }
  .badge-today { background: #fef3c7; color: #b45309; }
  .event-title { font-weight: 600; font-size: 0.93rem; margin-bottom: 2px; }
  .event-details { font-size: 0.8rem; color: var(--muted); }
  .event-location { font-size: 0.8rem; color: #334155; font-weight: 500; margin-top: 2px; }
  .empty-state { text-align: center; color: var(--muted); padding: 40px 20px; font-size: 0.9rem; }

  /* ---------- Модалка для календаря ---------- */
  .modal-overlay {
    position: fixed; inset: 0; background: rgba(0, 0, 0, 0.55);
    display: flex; align-items: flex-end; justify-content: center;
    z-index: 100; animation: fadeIn 0.2s;
  }
  @keyframes fadeIn { from { opacity: 0; } to { opacity: 1; } }
  .modal {
    background: #fff; width: 100%; max-width: 640px;
    max-height: 88vh; overflow-y: auto;
    border-radius: 20px 20px 0 0; padding: 16px 16px 24px;
    animation: slideUp 0.25s ease-out;
  }
  @keyframes slideUp { from { transform: translateY(100%); } to { transform: translateY(0); } }
  .modal-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; }
  .modal-header h2 { font-size: 1.05rem; font-weight: 700; }
  .modal-close {
    background: #f1f5f9; border: none; width: 32px; height: 32px;
    border-radius: 50%; font-size: 1.1rem; color: #64748b;
    cursor: pointer; display: flex; align-items: center; justify-content: center;
  }
  .modal-tabs {
    display: flex; gap: 6px; margin-bottom: 14px;
    border-bottom: 1px solid #e2e8f0; padding-bottom: 8px;
    overflow-x: auto; -webkit-overflow-scrolling: touch;
  }
  .tab-btn {
    border: 1px solid #e2e8f0; background: #fff; padding: 6px 12px;
    border-radius: 999px; font-size: 0.8rem; font-weight: 600;
    cursor: pointer; color: #64748b; white-space: nowrap; flex-shrink: 0;
  }
  .tab-btn.active { background: #1e293b; color: #fff; border-color: #1e293b; }
  .tab-panel { display: none; }
  .tab-panel.active { display: block; }
  .modal-hint { font-size: 0.82rem; color: #64748b; margin-bottom: 12px; line-height: 1.5; }
  .modal-hint b { color: #1e293b; }
  .gc-list { display: flex; flex-direction: column; gap: 8px; }
  .gc-link {
    display: flex; align-items: center; gap: 10px;
    background: #fff; border: 1px solid #e2e8f0; border-radius: 10px;
    padding: 11px 12px; text-decoration: none; color: #1e293b;
    transition: background 0.15s;
  }
  .gc-link:active { background: #f1f5f9; }
  .gc-date { font-weight: 700; font-size: 0.8rem; min-width: 76px; color: #0f172a; }
  .gc-title { flex: 1; font-size: 0.85rem; font-weight: 500; }
  .gc-action {
    font-size: 0.72rem; color: #fff; font-weight: 700;
    background: #2563eb; padding: 4px 8px; border-radius: 6px; white-space: nowrap;
  }
  .modal-action-btn {
    width: 100%; padding: 12px; border-radius: 10px; background: #10b981;
    color: #fff; border: none; font-size: 0.9rem; font-weight: 600; cursor: pointer;
    margin-top: 4px;
  }
  .modal-action-btn:active { background: #059669; }
  .instructions {
    padding-left: 20px; font-size: 0.85rem; line-height: 1.7;
    color: #334155; margin-bottom: 12px;
  }
  .instructions li { margin-bottom: 4px; }
  .instructions b { color: #1e293b; }
</style>
</head>
<body>

<header>
  <div class="header-top">
    <h1>🏆 Календарь 2027</h1>
    <div class="header-actions">
      <div class="counter" id="counter">✅ 0 / 50</div>
      <button class="export-btn" id="exportBtn" disabled>📊 Excel</button>
      <button class="export-btn cal" id="calBtn" disabled>📅 Календарь</button>
    </div>
  </div>

  <div class="filter-row" id="catFilters">
    <button class="filter-btn active" data-cat="all">Все</button>
    <button class="filter-btn" data-cat="pls">ПЛС</button>
    <button class="filter-btn" data-cat="mo">МО</button>
    <button class="filter-btn" data-cat="rus">Всероссийские</button>
    <button class="filter-btn" data-cat="int">Международные</button>
    <button class="reset-btn" id="resetBtn">Сбросить</button>
  </div>

  <div class="filter-row" id="monthFilters">
    <button class="filter-btn month-active" data-month="all">Все месяцы</button>
    <button class="filter-btn" data-month="01">Янв</button>
    <button class="filter-btn" data-month="02">Фев</button>
    <button class="filter-btn" data-month="03">Мар</button>
    <button class="filter-btn" data-month="04">Апр</button>
    <button class="filter-btn" data-month="05">Май</button>
    <button class="filter-btn" data-month="06">Июн</button>
    <button class="filter-btn" data-month="07">Июл</button>
    <button class="filter-btn" data-month="08">Авг</button>
    <button class="filter-btn" data-month="09">Сен</button>
    <button class="filter-btn" data-month="10">Окт</button>
    <button class="filter-btn" data-month="11">Ноя</button>
    <button class="filter-btn" data-month="tbd">Уточн.</button>
  </div>
</header>

<main id="app"></main>

<script>
const events = [
  { id: 1, month: "Январь", monthKey: "01", date: "24.01", isoStart: "2027-01-24", isoEnd: "2027-01-24", cat: "mo", title: "1 этап Кубка МО", details: "спортинг-компакт", location: "Спортинг Клуб Москва" },
  { id: 2, month: "Февраль", monthKey: "02", date: "14.02", isoStart: "2027-02-14", isoEnd: "2027-02-14", cat: "mo", title: "2 этап Кубка МО", details: "спортинг-компакт", location: "СОК «Бисерово-спортинг»" },
  { id: 3, month: "Март", monthKey: "03", date: "06.03", isoStart: "2027-03-06", isoEnd: "2027-03-06", cat: "mo", title: "3 этап Кубка МО", details: "спортинг-компакт", location: "Спортинг Клуб Москва" },
  { id: 4, month: "Март", monthKey: "03", date: "26–28.03", isoStart: "2027-03-26", isoEnd: "2027-03-28", cat: "rus", title: "1 этап Кубка России", details: "спортинг-компакт", location: "ФССККРА (Республика Адыгея)" },
  { id: 5, month: "Апрель", monthKey: "04", date: "04.04", isoStart: "2027-04-04", isoEnd: "2027-04-04", cat: "mo", title: "4 этап Кубка МО", details: "спортинг-компакт", location: "СК «Подольск»" },
  { id: 6, month: "Апрель", monthKey: "04", date: "09–11.04", isoStart: "2027-04-09", isoEnd: "2027-04-11", cat: "rus", title: "2 этап Кубка России", details: "спортинг-компакт", location: "СК «Профессионал» (Волгоград)" },
  { id: 7, month: "Апрель", monthKey: "04", date: "17–18.04", isoStart: "2027-04-17", isoEnd: "2027-04-18", cat: "pls", title: "1 этап «Родина-мать зовет!»", details: "ПЛС 2500 Мастер — Снукер-спортинг, личный зачёт", location: "Волгоград" },
  { id: 8, month: "Апрель", monthKey: "04", date: "23–25.04", isoStart: "2027-04-23", isoEnd: "2027-04-25", cat: "rus", title: "3 этап Кубка России", details: "спортинг-компакт", location: "СК «Тольятти-Спортинг» (Тольятти)" },
  { id: 9, month: "Апрель", monthKey: "04", date: "30.04–02.05", isoStart: "2027-04-30", isoEnd: "2027-05-02", cat: "rus", title: "1 этап Кубка России", details: "спортинг-дуплетная стрельба", location: "СК «Липецкий металлург» (Липецк)" },
  { id: 10, month: "Май", monthKey: "05", date: "08.05", isoStart: "2027-05-08", isoEnd: "2027-05-08", cat: "mo", title: "5 этап Кубка МО", details: "спортинг-компакт", location: "Лисья Нора" },
  { id: 11, month: "Май", monthKey: "05", date: "14–16.05", isoStart: "2027-05-14", isoEnd: "2027-05-16", cat: "rus", title: "4 этап Кубка России", details: "спортинг-компакт", location: "СК «Брянск» (Брянск)" },
  { id: 12, month: "Май", monthKey: "05", date: "15–16.05", isoStart: "2027-05-15", isoEnd: "2027-05-16", cat: "pls", title: "2 этап «Один в поле не воин»", details: "ПЛС 3500 Гран-При — Дуплетный спортинг, командный зачёт", location: "Тула" },
  { id: 13, month: "Май", monthKey: "05", date: "20–23.05", isoStart: "2027-05-20", isoEnd: "2027-05-23", cat: "int", title: "Чемпионат Европы", details: "спортинг", location: "Венгрия" },
  { id: 14, month: "Май", monthKey: "05", date: "22.05", isoStart: "2027-05-22", isoEnd: "2027-05-22", cat: "mo", title: "Соревнования МО по стендовой стрельбе", details: "скит / трап", location: "Лисья Нора" },
  { id: 15, month: "Май", monthKey: "05", date: "23.05", isoStart: "2027-05-23", isoEnd: "2027-05-23", cat: "mo", title: "6 этап Кубка МО", details: "спортинг-компакт", location: "СОК «Бисерово-спортинг»" },
  { id: 16, month: "Май", monthKey: "05", date: "28–30.05", isoStart: "2027-05-28", isoEnd: "2027-05-30", cat: "rus", title: "5 этап Кубка России", details: "спортинг-компакт", location: "СК «Малые Карелы» (Архангельск)" },
  { id: 17, month: "Май", monthKey: "05", date: "29–30.05", isoStart: "2027-05-29", isoEnd: "2027-05-30", cat: "pls", title: "3 этап «Пушкин АС»", details: "ПЛС 1500 Вызов — Дуплетный спортинг, личный зачёт", location: "Москва" },
  { id: 18, month: "Июнь", monthKey: "06", date: "11–13.06", isoStart: "2027-06-11", isoEnd: "2027-06-13", cat: "rus", title: "Чемпионат России", details: "спортинг-дуплетная стрельба", location: "СК «Охотничья заимка» (Омск)" },
  { id: 19, month: "Июнь", monthKey: "06", date: "16–19.06", isoStart: "2027-06-16", isoEnd: "2027-06-19", cat: "int", title: "Чемпионат Европы", details: "спортинг-компакт", location: "Великобритания" },
  { id: 20, month: "Июнь", monthKey: "06", date: "19–20.06", isoStart: "2027-06-19", isoEnd: "2027-06-20", cat: "pls", title: "4 этап «Князь Владимир»", details: "ПЛС 2500 Мастер — Снукер-спортинг, личный зачёт", location: "Владимир" },
  { id: 21, month: "Июнь", monthKey: "06", date: "20.06", isoStart: "2027-06-20", isoEnd: "2027-06-20", cat: "mo", title: "7 этап Кубка МО", details: "спортинг-компакт", location: "СК «Подольск»" },
  { id: 22, month: "Июнь", monthKey: "06", date: "25–27.06", isoStart: "2027-06-25", isoEnd: "2027-06-27", cat: "rus", title: "6 этап Кубка России", details: "спортинг-компакт", location: "СЦ «Демидовский» (Нижний Тагил)" },
  { id: 23, month: "Июль", monthKey: "07", date: "03.07", isoStart: "2027-07-03", isoEnd: "2027-07-03", cat: "pls", title: "5 этап «Чесменский бой»", details: "ПЛС 750 Блиц — Спорттрап, личный зачёт", location: "Москва" },
  { id: 24, month: "Июль", monthKey: "07", date: "04.07", isoStart: "2027-07-04", isoEnd: "2027-07-04", cat: "mo", title: "8 этап Кубка МО", details: "спортинг-компакт", location: "Спортинг Клуб Москва" },
  { id: 25, month: "Июль", monthKey: "07", date: "08–11.07", isoStart: "2027-07-08", isoEnd: "2027-07-11", cat: "rus", title: "Чемпионат России", details: "спортинг", location: "ССК «Лисья нора» (Московская обл.)" },
  { id: 26, month: "Июль", monthKey: "07", date: "15–18.07", isoStart: "2027-07-15", isoEnd: "2027-07-18", cat: "int", title: "Чемпионат Мира", details: "спортинг", location: "Италия" },
  { id: 27, month: "Июль", monthKey: "07", date: "16–18.07", isoStart: "2027-07-16", isoEnd: "2027-07-18", cat: "rus", title: "7 этап Кубка России", details: "спортинг-компакт", location: "СК «Ижора» (Санкт-Петербург)" },
  { id: 28, month: "Июль", monthKey: "07", date: "18.07", isoStart: "2027-07-18", isoEnd: "2027-07-18", cat: "mo", title: "Чемпионат МО", details: "спортинг-дуплетная стрельба", location: "ТССК «Цитадель» (Тульская область)" },
  { id: 29, month: "Июль", monthKey: "07", date: "24–25.07", isoStart: "2027-07-24", isoEnd: "2027-07-25", cat: "pls", title: "6 этап «Александр Невский»", details: "ПЛС 2500 Мастер — Спорттрап, личный зачёт", location: "Санкт-Петербург" },
  { id: 30, month: "Июль", monthKey: "07", date: "29.07–01.08", isoStart: "2027-07-29", isoEnd: "2027-08-01", cat: "rus", title: "Чемпионат России", details: "спортинг-компакт", location: "ССК «Олимпиец» (Санкт-Петербург)" },
  { id: 31, month: "Август", monthKey: "08", date: "07.08", isoStart: "2027-08-07", isoEnd: "2027-08-07", cat: "pls", title: "7 этап «Салют Победы»", details: "ПЛС 750 Блиц — Спорттрап, личный зачёт", location: "Москва" },
  { id: 32, month: "Август", monthKey: "08", date: "07.08", isoStart: "2027-08-07", isoEnd: "2027-08-07", cat: "mo", title: "Соревнования МО по стендовой стрельбе", details: "трап / скит", location: "Лисья Нора" },
  { id: 33, month: "Август", monthKey: "08", date: "08.08", isoStart: "2027-08-08", isoEnd: "2027-08-08", cat: "mo", title: "9 этап Кубка МО", details: "спортинг-компакт", location: "СК «Подольск»" },
  { id: 34, month: "Август", monthKey: "08", date: "13–15.08", isoStart: "2027-08-13", isoEnd: "2027-08-15", cat: "rus", title: "8 этап Кубка России", details: "спортинг-компакт", location: "СК «Сабантуй» (РТ, п. Богатые Сабы)" },
  { id: 35, month: "Август", monthKey: "08", date: "21–22.08", isoStart: "2027-08-21", isoEnd: "2027-08-22", cat: "pls", title: "8 этап «Волга, Волга...»", details: "ПЛС 3500 Гран-При — Дуплетный спортинг, командный зачёт", location: "Тольятти" },
  { id: 36, month: "Август", monthKey: "08", date: "22.08", isoStart: "2027-08-22", isoEnd: "2027-08-22", cat: "mo", title: "Чемпионат МО", details: "спортинг-компакт", location: "Лисья Нора" },
  { id: 37, month: "Август", monthKey: "08", date: "27–29.08", isoStart: "2027-08-27", isoEnd: "2027-08-29", cat: "rus", title: "9 этап Кубка России", details: "спортинг-компакт", location: "СК «Владимир» (Владимир)" },
  { id: 38, month: "Сентябрь", monthKey: "09", date: "04–05.09", isoStart: "2027-09-04", isoEnd: "2027-09-05", cat: "pls", title: "9 этап «Бородинская битва»", details: "ПЛС 3500 Гран-При — Спорттрап, личный зачёт", location: "Москва" },
  { id: 39, month: "Сентябрь", monthKey: "09", date: "05.09", isoStart: "2027-09-05", isoEnd: "2027-09-05", cat: "mo", title: "10 этап Кубка МО", details: "спортинг-компакт", location: "СОК «Бисерово-спортинг»" },
  { id: 40, month: "Сентябрь", monthKey: "09", date: "10–12.09", isoStart: "2027-09-10", isoEnd: "2027-09-12", cat: "rus", title: "2 этап Кубка России", details: "спортинг-дуплетная стрельба", location: "СК «Холодная гора» (Белогорск)" },
  { id: 41, month: "Сентябрь", monthKey: "09", date: "17–19.09", isoStart: "2027-09-17", isoEnd: "2027-09-19", cat: "rus", title: "10 этап Кубка России", details: "спортинг-компакт", location: "СК «Магнум» (Барнаул)" },
  { id: 42, month: "Сентябрь", monthKey: "09", date: "18–19.09", isoStart: "2027-09-18", isoEnd: "2027-09-19", cat: "pls", title: "Суперкубок Лиги", details: "—", location: "Москва" },
  { id: 43, month: "Сентябрь", monthKey: "09", date: "24–26.09", isoStart: "2027-09-24", isoEnd: "2027-09-26", cat: "rus", title: "11 этап Кубка России", details: "спортинг-компакт", location: "СК «Цитадель» (Тула)" },
  { id: 44, month: "Октябрь", monthKey: "10", date: "02.10", isoStart: "2027-10-02", isoEnd: "2027-10-02", cat: "mo", title: "Соревнования МО «Золотая осень» / Первенство МО", details: "трап / скит", location: "Лисья Нора" },
  { id: 45, month: "Октябрь", monthKey: "10", date: "03.10", isoStart: "2027-10-03", isoEnd: "2027-10-03", cat: "mo", title: "11 этап Кубка МО", details: "спортинг-компакт", location: "СК «Подольск»" },
  { id: 46, month: "Октябрь", monthKey: "10", date: "14–17.10", isoStart: "2027-10-14", isoEnd: "2027-10-17", cat: "rus", title: "Финал Кубка России", details: "спортинг-компакт", location: "СК «Тольятти-Спортинг» (Тольятти)" },
  { id: 47, month: "Октябрь", monthKey: "10", date: "23–24.10", isoStart: "2027-10-23", isoEnd: "2027-10-24", cat: "mo", title: "Финал Кубка МО", details: "спортинг-компакт", location: "Спортинг Клуб Москва" },
  { id: 48, month: "Октябрь", monthKey: "10", date: "30.10 (предв.)", isoStart: "2027-10-30", isoEnd: "2027-10-30", cat: "pls", title: "Торжественное закрытие сезона: Большой приз Лиги", details: "Награждение Чемпиона и Чемпионки Лиги", location: "Москва" },
  { id: 49, month: "Ноябрь", monthKey: "11", date: "17–20.11", isoStart: "2027-11-17", isoEnd: "2027-11-20", cat: "int", title: "Чемпионат Мира", details: "спортинг-компакт", location: "Таиланд" },
  { id: 50, month: "Дата уточняется", monthKey: "tbd", date: "Дата уточн.", isoStart: null, isoEnd: null, cat: "mo", title: "Кубок трёх стендов (1, 2, 3 этапы)", details: "спортинг-дуплетная стрельба", location: "Место объявят дополнительно" }
];

const catNames = { pls: "ПЛС", mo: "МО", rus: "Всероссийские", int: "Международные" };
const STORAGE_KEY = "shooting_calendar_2027_checked_v2";

let checkedState = {};
try { checkedState = JSON.parse(localStorage.getItem(STORAGE_KEY)) || {}; } catch (e) { checkedState = {}; }

let currentFilter = "all";
let currentMonth = "all";

const app = document.getElementById("app");
const counterEl = document.getElementById("counter");
const exportBtn = document.getElementById("exportBtn");
const calBtn = document.getElementById("calBtn");

function getTodayStr() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
}
let todayStr = getTodayStr();

function isPast(ev) { return ev.isoEnd && ev.isoEnd < todayStr; }
function isTodayOrOngoing(ev) { return ev.isoStart && ev.isoEnd && ev.isoStart <= todayStr && todayStr <= ev.isoEnd; }
function saveState() { try { localStorage.setItem(STORAGE_KEY, JSON.stringify(checkedState)); } catch (e) {} }

function updateCounter() {
  const done = events.filter(e => checkedState[e.id]).length;
  counterEl.textContent = `✅ ${done} / ${events.length}`;
  exportBtn.disabled = done === 0;
  calBtn.disabled = done === 0;
}

function render() {
  app.innerHTML = "";
  let lastMonth = "";
  let shown = 0;

  events.forEach(ev => {
    if (currentFilter !== "all" && ev.cat !== currentFilter) return;
    if (currentMonth !== "all" && ev.monthKey !== currentMonth) return;
    shown++;

    if (ev.month !== lastMonth) {
      lastMonth = ev.month;
      const mh = document.createElement("div");
      mh.className = "month-title";
      mh.textContent = ev.month;
      app.appendChild(mh);
    }

    const isChecked = !!checkedState[ev.id];
    const past = isPast(ev);
    const today = isTodayOrOngoing(ev);

    const card = document.createElement("div");
    card.className = "event-card" + (isChecked ? " checked" : "") + (past ? " past" : "") + (today ? " today" : "");

    let statusBadge = "";
    if (past) statusBadge = `<span class="badge badge-past">прошло</span>`;
    else if (today) statusBadge = `<span class="badge badge-today">сегодня / идёт</span>`;

    card.innerHTML = `
      <div class="checkbox"><svg viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"></polyline></svg></div>
      <div class="event-content">
        <div class="event-meta">
          <span class="event-date">${ev.date}</span>
          <span class="badge badge-${ev.cat}">${catNames[ev.cat]}</span>
          ${statusBadge}
        </div>
        <div class="event-title">${ev.title}</div>
        <div class="event-details">${ev.details}</div>
        <div class="event-location">📍 ${ev.location}</div>
      </div>
    `;

    card.addEventListener("click", () => {
      checkedState[ev.id] = !checkedState[ev.id];
      saveState();
      updateCounter();
      card.classList.toggle("checked", !!checkedState[ev.id]);
    });

    app.appendChild(card);
  });

  if (shown === 0) {
    const empty = document.createElement("div");
    empty.className = "empty-state";
    empty.textContent = "По выбранным фильтрам соревнований нет.";
    app.appendChild(empty);
  }
  updateCounter();
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 2000);
}

/* ---------- Excel ---------- */
function escapeCsvCell(val) {
  const s = String(val ?? "");
  return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

function exportCheckedToExcel() {
  const checkedEvents = events.filter(e => checkedState[e.id]);
  if (checkedEvents.length === 0) { alert("Сначала отметьте хотя бы одно соревнование."); return; }
  const rows = [["Месяц", "Дата", "Категория", "Соревнование", "Дисциплина / Детали", "Место проведения"]];
  checkedEvents.forEach(ev => rows.push([ev.month, ev.date, catNames[ev.cat], ev.title, ev.details, ev.location]));

  if (window.XLSX) {
    try {
      const ws = XLSX.utils.aoa_to_sheet(rows);
      ws["!cols"] = [{ wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 42 }, { wch: 42 }, { wch: 30 }];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Отмеченные");
      const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
      downloadBlob(new Blob([wbout], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), "Соревнования_2027_отмеченные.xlsx");
      return;
    } catch (err) { console.warn("XLSX failed, fallback CSV", err); }
  }
  const csv = "\uFEFF" + rows.map(r => r.map(escapeCsvCell).join(";")).join("\r\n");
  downloadBlob(new Blob([csv], { type: "text/csv;charset=utf-8;" }), "Соревнования_2027_отмеченные.csv");
}

/* ---------- Календарь ---------- */
function formatStamp(d) { return d.toISOString().replace(/[-:]/g, "").split(".")[0] + "Z"; }
function escapeICS(s) { return String(s ?? "").replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\r?\n/g, "\\n"); }

function downloadIcsFile() {
  const allChecked = events.filter(e => checkedState[e.id]);
  const withDates = allChecked.filter(e => e.isoStart && e.isoEnd);
  const skipped = allChecked.length - withDates.length;

  if (withDates.length === 0) {
    alert("Нет отмеченных событий с конкретной датой.");
    return;
  }

  const stamp = formatStamp(new Date());
  const lines = [
    "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Shooting Calendar 2027//RU",
    "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
    "X-WR-CALNAME:Стрельба 2027", "X-WR-TIMEZONE:Europe/Moscow"
  ];

  withDates.forEach(ev => {
    const dtStart = ev.isoStart.replace(/-/g, "");
    const endDt = new Date(ev.isoEnd + "T00:00:00");
    endDt.setDate(endDt.getDate() + 1);
    const dtEnd = endDt.toISOString().slice(0, 10).replace(/-/g, "");

    lines.push("BEGIN:VEVENT");
    lines.push("UID:shooting2027-" + ev.id + "@shooting-calendar");
    lines.push("DTSTAMP:" + stamp);
    lines.push("DTSTART;VALUE=DATE:" + dtStart);
    lines.push("DTEND;VALUE=DATE:" + dtEnd);
    lines.push("SUMMARY:" + escapeICS(`[${catNames[ev.cat]}] ${ev.title}`));
    lines.push("LOCATION:" + escapeICS(ev.location));
    lines.push("DESCRIPTION:" + escapeICS(`${ev.details}\nКатегория: ${catNames[ev.cat]}\nДаты: ${ev.date}`));
    lines.push("BEGIN:VALARM");
    lines.push("TRIGGER:-P1D");
    lines.push("ACTION:DISPLAY");
    lines.push("DESCRIPTION:" + escapeICS(`Завтра: ${ev.title}`));
    lines.push("END:VALARM");
    lines.push("END:VEVENT");
  });
  lines.push("END:VCALENDAR");

  const blob = new Blob([lines.join("\r\n")], { type: "text/calendar;charset=utf-8" });
  // ASCII-имя надёжнее на iOS
  downloadBlob(blob, "shooting_2027.ics");

  if (skipped > 0) {
    setTimeout(() => alert(`Пропущено событий без даты: ${skipped}`), 400);
  }
}

/* ---------- Google Calendar ссылки ---------- */
function buildGoogleCalendarUrl(ev) {
  const title = `[${catNames[ev.cat]}] ${ev.title}`;
  const details = `${ev.details}\nКатегория: ${catNames[ev.cat]}\nДаты: ${ev.date}`;
  const start = ev.isoStart.replace(/-/g, "");
  const endDate = new Date(ev.isoEnd + "T00:00:00");
  endDate.setDate(endDate.getDate() + 1);
  const end = endDate.toISOString().slice(0, 10).replace(/-/g, "");
  return `https://calendar.google.com/calendar/render?action=TEMPLATE`
    + `&text=${encodeURIComponent(title)}`
    + `&dates=${start}/${end}`
    + `&details=${encodeURIComponent(details)}`
    + `&location=${encodeURIComponent(ev.location)}`;
}

function openCalendarModal() {
  const checkedEvents = events.filter(e => checkedState[e.id]);
  const withDates = checkedEvents.filter(e => e.isoStart && e.isoEnd);

  const overlay = document.createElement("div");
  overlay.className = "modal-overlay";
  overlay.addEventListener("click", (e) => { if (e.target === overlay) overlay.remove(); });

  let gcListHtml = "";
  if (withDates.length === 0) {
    gcListHtml = '<p class="modal-hint">Нет отмеченных событий с конкретной датой.</p>';
  } else {
    gcListHtml = withDates.map(ev => `
      <a class="gc-link" href="${buildGoogleCalendarUrl(ev)}" target="_blank" rel="noopener">
        <span class="gc-date">${ev.date}</span>
        <span class="gc-title">${ev.title}</span>
        <span class="gc-action">Добавить →</span>
      </a>
    `).join("");
  }

  overlay.innerHTML = `
    <div class="modal">
      <div class="modal-header">
        <h2>📅 Добавить в календарь</h2>
        <button class="modal-close" id="modalCloseBtn">✕</button>
      </div>

      <div class="modal-tabs">
        <button class="tab-btn active" data-tab="google">Google Calendar</button>
        <button class="tab-btn" data-tab="ics">.ics файл</button>
        <button class="tab-btn" data-tab="batch">Пакетный импорт</button>
      </div>

      <div class="tab-panel active" data-panel="google">
        <p class="modal-hint">
          Нажмите на событие — откроется Google Calendar с заполненной формой. Останется нажать <b>«Сохранить»</b>. Работает на iPhone без настроек.
          <br><br>
          💡 Чтобы события отображались и в родном <b>Календаре iPhone</b>, добавьте Google-аккаунт:<br>
          <b>Настройки → Почта → Аккаунты → Google</b> (и включите «Календари»).
        </p>
        <div class="gc-list">${gcListHtml}</div>
      </div>

      <div class="tab-panel" data-panel="ics">
        <p class="modal-hint">
          Скачает файл <b>shooting_2027.ics</b> в «Файлы». На Mac/PC откроется двойным кликом — там импорт работает без проблем. На iPhone используйте вкладку <b>«Пакетный импорт»</b>.
        </p>
        <button class="modal-action-btn" id="downloadIcsBtn">📥 Скачать .ics</button>
      </div>

      <div class="tab-panel" data-panel="batch">
        <p class="modal-hint"><b>Как импортировать все события сразу (через Google Calendar):</b></p>
        <ol class="instructions">
          <li>Нажмите <b>«Скачать .ics»</b> (вкладка «.ics файл»)</li>
          <li>Откройте <b>Safari</b> → перейдите на <b>calendar.google.com</b></li>
          <li>Войдите в Google-аккаунт</li>
          <li>Нажмите <b>aA</b> в адресной строке → <b>Запросить настольный веб-сайт</b></li>
          <li>Нажмите шестерёнку ⚙️ → <b>Настройки</b></li>
          <li>Слева: <b>Импорт и экспорт</b> → <b>Импорт</b></li>
          <li>Выберите файл <b>shooting_2027.ics</b> из «Файлов» → <b>Импорт</b></li>
        </ol>
        <p class="modal-hint">
          ✅ Все события появятся в Google Calendar.<br>
          ✅ Если Google-аккаунт добавлен в iPhone (<b>Настройки → Почта → Аккаунты → Google</b>), они автоматически появятся в родном Календаре.
        </p>
      </div>
    </div>
  `;

  document.body.appendChild(overlay);

  overlay.querySelector("#modalCloseBtn").addEventListener("click", () => overlay.remove());

  overlay.querySelectorAll(".tab-btn").forEach(btn => {
    btn.addEventListener("click", () => {
      overlay.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
      overlay.querySelectorAll(".tab-panel").forEach(p => p.classList.remove("active"));
      btn.classList.add("active");
      overlay.querySelector(`.tab-panel[data-panel="${btn.dataset.tab}"]`).classList.add("active");
    });
  });

  overlay.querySelector("#downloadIcsBtn").addEventListener("click", downloadIcsFile);
}

exportBtn.addEventListener("click", exportCheckedToExcel);
calBtn.addEventListener("click", openCalendarModal);

/* ---------- Фильтры ---------- */
document.querySelectorAll("#catFilters .filter-btn").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll("#catFilters .filter-btn").forEach(b => b.classList.remove("active"));
    btn.classList.add("active");
    currentFilter = btn.dataset.cat;
    render();
  });
});

document.querySelectorAll("#monthFilters .filter-btn").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll("#monthFilters .filter-btn").forEach(b => b.classList.remove("month-active"));
    btn.classList.add("month-active");
    currentMonth = btn.dataset.month;
    render();
  });
});

document.getElementById("resetBtn").addEventListener("click", () => {
  if (confirm("Сбросить все ручные отметки?")) {
    checkedState = {};
    saveState();
    render();
  }
});

setInterval(() => {
  const t = getTodayStr();
  if (t !== todayStr) { todayStr = t; render(); }
}, 60000);

document.addEventListener("visibilitychange", () => {
  if (!document.hidden) {
    const t = getTodayStr();
    if (t !== todayStr) { todayStr = t; render(); }
  }
});

render();
</script>
</body>
</html>
