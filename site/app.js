// Purpose: Render the public baseball dashboard from validated static data.
// Input: data.json generated from the Excel workbook.
// Output: Interactive team, game, player, comparison, and leaderboard views.
// Dependencies: Modern browser APIs only.
// Example: Open index.html through a local web server or GitHub Pages.

let db;
const state = { season: "all", event: "all", opponent: "all", startDate: "", endDate: "", playerTab: "batting", compareTab: "batting", leaderTab: "batting", leaderSort: { batting: { field: "ops", direction: "desc" }, pitching: { field: "era6", direction: "asc" }, fielding: { field: "fp", direction: "desc" } }, minPa: 0, search: "", compareIds: [] };
const $ = (selector) => document.querySelector(selector);
const esc = (value) => String(value ?? "").replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[char]);
const fmt = (value, digits = 0) => value == null || !Number.isFinite(value) ? "—" : digits === 3 ? value.toFixed(digits).replace(/^0\./, ".") : digits ? value.toFixed(digits) : String(value);
const rate = (top, bottom) => bottom > 0 ? top / bottom : null;
const sum = (rows, field) => rows.reduce((total, row) => total + (row[field] || 0), 0);
const player = (id) => db.players.find((item) => item.id === id);
const game = (id) => db.games.find((item) => item.id === id);
const playerLink = (item) => `<a href="#player/${encodeURIComponent(item.id)}">${esc(item.name)}</a>`;
const gameLink = (item) => `<a href="#game/${encodeURIComponent(item.id)}">${esc(item.opponent)}</a>`;
const statusBadge = (item) => item.status === "scheduled" ? '<span class="badge future">未完成</span>' : `<span class="badge ${item.result === "W" ? "win" : "loss"}">${item.result === "W" ? "勝" : item.result === "L" ? "敗" : "和"}</span>`;
const score = (item) => item.status === "completed" ? `<span class="score">${item.team_runs} : ${item.opponent_runs}</span>` : "—";
const gSet = () => new Set(db.games.filter((item) => (state.season === "all" || item.season === state.season) && (state.event === "all" || item.event === state.event) && (state.opponent === "all" || item.opponent === state.opponent) && (!state.startDate || item.date >= state.startDate) && (!state.endDate || item.date <= state.endDate)).map((item) => item.id));
const selectedGames = () => db.games.filter((item) => gSet().has(item.id)).sort((a, b) => a.date.localeCompare(b.date));
const qualificationGames = () => selectedGames().filter((item) => item.status === "completed").length;
const records = (kind, playerId = null) => db[kind].filter((row) => gSet().has(row.game_id) && (!playerId || row.player_id === playerId));
const cards = (items) => `<div class="grid cards">${items.map(([label, value, detail]) => `<div class="stat-card"><div class="label">${esc(label)}</div><div class="value">${esc(value)}</div><div class="detail">${esc(detail)}</div></div>`).join("")}</div>`;
const section = (title, note, content) => `<section class="section"><div class="section-head"><h2>${esc(title)}</h2><p>${esc(note || "")}</p></div>${content}</section>`;
const table = (headers, rows) => `<div class="table-wrap"><table><thead><tr>${headers.map(([label, numeric]) => `<th class="${numeric ? "num" : ""}">${esc(label)}</th>`).join("")}</tr></thead><tbody>${rows.join("") || `<tr><td colspan="${headers.length}" class="muted">此範圍沒有紀錄</td></tr>`}</tbody></table></div>`;
const rowHtml = (values, numeric = []) => `<tr>${values.map((value, index) => `<td class="${numeric.includes(index) ? "num" : ""}">${value}</td>`).join("")}</tr>`;
const pageHead = (kicker, title, intro) => `<div class="page-head"><div><div class="kicker">${esc(kicker)}</div><h1>${esc(title)}</h1><p>${esc(intro)}</p></div></div>`;

function batting(rows) {
  const keys = ["games", "pa", "ab", "runs", "singles", "doubles", "triples", "hr", "hits", "rbi", "bb", "so", "hbp", "sb", "cs", "sf"];
  const s = Object.fromEntries(keys.map((key) => [key, sum(rows, key)]));
  s.tb = s.singles + 2 * s.doubles + 3 * s.triples + 4 * s.hr;
  s.avg = rate(s.hits, s.ab); s.obp = rate(s.hits + s.bb + s.hbp, s.ab + s.bb + s.hbp + s.sf);
  s.slg = rate(s.tb, s.ab); s.ops = s.obp == null || s.slg == null ? null : s.obp + s.slg;
  s.iso = s.slg == null || s.avg == null ? null : s.slg - s.avg;
  s.bbPct = rate(s.bb, s.pa); s.kPct = rate(s.so, s.pa); s.sbPct = rate(s.sb, s.sb + s.cs);
  return s;
}
function pitching(rows) {
  const keys = ["games", "wins", "losses", "saves", "outs", "batters_faced", "pitches", "runs", "earned_runs", "so", "hits", "bb", "hbp"];
  const s = Object.fromEntries(keys.map((key) => [key, sum(rows, key)]));
  s.era6 = rate(s.earned_runs * 18, s.outs); s.whip = rate((s.hits + s.bb) * 3, s.outs);
  s.kbb = rate(s.so, s.bb); s.kPer6 = rate(s.so * 18, s.outs); s.bbPer6 = rate(s.bb * 18, s.outs);
  s.hrComplete = rows.length > 0 && rows.every((row) => Number.isFinite(row.hr));
  const rawFip6 = rate((13 * sum(rows, "hr") + 3 * (s.bb + s.hbp) - 2 * s.so) * 2, s.outs);
  s.fip6 = s.hrComplete && rawFip6 != null ? rawFip6 + 2.07 : null;
  return s;
}
function fielding(rows) {
  const keys = ["games", "throw_errors", "fly_errors", "errors", "po", "assists", "sba", "cs", "dp", "tp", "pb", "pickoffs", "chances"];
  const s = Object.fromEntries(keys.map((key) => [key, sum(rows, key)]));
  s.fp = rate(s.po + s.assists, s.chances); return s;
}
const bRows = (id = null) => records("batting", id);
const pRows = (id = null) => records("pitching", id);
const fRows = (id = null) => records("fielding", id);

function battingTrend(playerId = null) {
  const completed = selectedGames().filter((item) => item.status === "completed");
  let rows = [];
  return completed.map((item) => {
    rows = rows.concat(db.batting.filter((row) => row.game_id === item.id && (!playerId || row.player_id === playerId)));
    const s = batting(rows);
    return { label: item.opponent, date: item.date.slice(5), avg: s.avg, obp: s.obp, slg: s.slg };
  });
}
function trendChart(points, title = "累積打擊趨勢") {
  if (!points.length) return '<div class="empty">目前沒有可繪製的比賽紀錄。</div>';
  const width = 720, height = 270, left = 44, right = 20, top = 18, bottom = 55;
  const values = points.flatMap((point) => [point.avg, point.obp, point.slg]).filter((value) => value != null);
  if (!values.length) return '<div class="empty">目前沒有可計算的打擊比率。</div>';
  const max = Math.max(0.6, Math.ceil(Math.max(...values) * 5) / 5);
  const x = (index) => left + index * (width - left - right) / Math.max(1, points.length - 1);
  const y = (value) => top + (max - value) * (height - top - bottom) / max;
  const ticks = [0, .25, .5, .75, 1].filter((fraction) => fraction * max <= max);
  const grid = ticks.map((fraction) => { const yy = y(fraction * max); return `<line x1="${left}" x2="${width - right}" y1="${yy}" y2="${yy}" class="chart-grid"/><text x="${left - 9}" y="${yy + 4}" text-anchor="end" class="chart-tick">${fmt(fraction * max, 2)}</text>`; }).join("");
  const lines = [["avg", "AVG"], ["obp", "OBP"], ["slg", "SLG"]].map(([key, label]) => {
    const available = points.map((point, index) => ({ value: point[key], index })).filter((point) => point.value != null);
    if (!available.length) return "";
    const coords = available.map((point) => `${x(point.index)},${y(point.value)}`).join(" ");
    return `<polyline class="chart-line ${key}" points="${coords}"/>${available.map((point) => `<circle class="chart-dot ${key}" cx="${x(point.index)}" cy="${y(point.value)}" r="4"><title>${esc(points[point.index].date)} ${esc(points[point.index].label)} · ${label} ${fmt(point.value, 3)}</title></circle>`).join("")}`;
  }).join("");
  const labels = points.map((point, index) => `<text x="${x(index)}" y="${height - 28}" text-anchor="middle" class="chart-label">${esc(point.date)}</text><text x="${x(index)}" y="${height - 10}" text-anchor="middle" class="chart-label secondary">${esc(point.label.length > 5 ? point.label.slice(0, 5) + "…" : point.label)}</text>`).join("");
  return `<div class="chart-shell"><div class="chart-legend"><span class="legend avg">AVG</span><span class="legend obp">OBP</span><span class="legend slg">SLG</span></div><svg class="trend-chart" viewBox="0 0 ${width} ${height}" role="img" aria-label="${esc(title)}：按比賽累積計算 AVG、OBP、SLG">${grid}${lines}${labels}</svg><p class="chart-caption">逐場累積；每一點由當時範圍內的原始數量重新計算。</p></div>`;
}
function leaderSpot(label, metric, digits, minimumPa = qualificationGames()) {
  const ranked = db.players.map((item) => ({ item, s: batting(bRows(item.id)) })).filter(({ s }) => s.pa > 0 && s.pa >= minimumPa && s[metric] != null).sort((a, b) => b.s[metric] - a.s[metric]);
  if (!ranked.length) return `<div class="leader-spot"><span>${esc(label)}</span><strong>—</strong><small>目前沒有符合條件的選手</small></div>`;
  const best = ranked[0].s[metric];
  const leaders = ranked.filter(({ s }) => s[metric] === best);
  return `<div class="leader-spot"><span>${esc(label)}</span><strong>${fmt(best, digits)}</strong>${leaders.length > 1 ? `<span class="leader-tie">並列 ${leaders.length} 人</span>` : ""}<div class="leader-players">${leaders.map(({ item, s }) => `<small>#${esc(item.jersey)} ${playerLink(item)} · ${s.pa} PA</small>`).join("")}</div></div>`;
}

function renderHome() {
  const games = selectedGames(), complete = games.filter((item) => item.status === "completed");
  const b = batting(bRows()), p = pitching(pRows()), f = fielding(fRows());
  const wins = complete.filter((item) => item.result === "W").length, losses = complete.filter((item) => item.result === "L").length;
  const gameRows = [...games].reverse().map((item) => rowHtml([esc(item.date), esc(item.matchup), score(item), statusBadge(item), esc(item.venue), `<a href="#game/${encodeURIComponent(item.id)}">查看紀錄 →</a>`], [2]));
  const recent = table([["日期"], ["對戰組合"], ["虎霸 : 對手", true], ["結果"], ["地點"], ["明細"]], gameRows);
  const coverage = new Set(fRows().map((row) => row.game_id)).size;
  const winRate = rate(wins, complete.length);
  return `<div class="dashboard-head"><div class="dashboard-intro"><div class="kicker">TIGER OB · PERFORMANCE DASHBOARD</div><h1>球隊表現，一眼掌握。</h1><p>虎霸 · ${esc(state.season === "all" ? "所有賽季" : state.season + " 賽季")} · ${esc(state.event === "all" ? "全部賽事" : state.event)} · ${esc(state.startDate)} 至 ${esc(state.endDate)} · ${esc(state.opponent === "all" ? "全部對手" : state.opponent)}。</p></div><div class="record-block"><span>球隊戰績</span><strong>${wins}<em>–</em>${losses}</strong><small>勝率 ${fmt(winRate, 3)} · 得 ${sum(complete, "team_runs")} / 失 ${sum(complete, "opponent_runs")} · 分差 ${sum(complete, "team_runs") - sum(complete, "opponent_runs")}</small></div></div>` +
    `<div class="overview-strip">${[["出賽", complete.length, "場"], ["選手", db.players.length, "人"], ["AVG", fmt(b.avg, 3), "團隊打擊率"], ["OBP", fmt(b.obp, 3), "團隊上壘率"], ["OPS", fmt(b.ops, 3), "團隊攻擊指數"], ["ERA₆", fmt(p.era6, 2), "6 局制防禦率"]].map(([label, value, sub]) => `<div class="overview-stat"><span>${label}</span><strong>${value}</strong><small>${sub}</small></div>`).join("")}</div>` +
    `<div class="dashboard-grid"><section class="panel trend-panel"><div class="section-head"><div><div class="kicker">FORM</div><h2>團隊打擊趨勢</h2></div><p>按比賽累積</p></div>${trendChart(battingTrend())}</section><section class="panel leader-panel"><div class="section-head"><div><div class="kicker">LEADERS</div><h2>打擊領先者</h2></div><a class="text-link" href="#leaders">查看完整排行 →</a></div><div class="leader-spots">${leaderSpot("安打王", "hits", 0)}${leaderSpot("得分王", "runs", 0)}${leaderSpot("打點王", "rbi", 0)}${leaderSpot("上壘率", "obp", 3)}${leaderSpot("長打率", "slg", 3)}</div><p class="micro-note">入選門檻：至少 ${complete.length} PA（本範圍球隊已完成 ${complete.length} 場）；並列第一者全部列出。</p></section></div>` +
    section("逐場賽事", `${games.length} 場 · 依虎霸比分呈現，點選各場明細查看攻守紀錄`, recent) +
    `<div class="coverage-note"><strong>資料涵蓋</strong><span>打擊 ${new Set(bRows().map((row) => row.game_id)).size} 場 · 投球 ${new Set(pRows().map((row) => row.game_id)).size} 場 · 守備 ${coverage} 場。守備資料尚未涵蓋全部比賽。</span><a href="#data-methods">查看資料指標說明 →</a></div>`;
}

function gameRows(kind, gameId) {
  const rows = db[kind].filter((item) => item.game_id === gameId);
  if (kind === "batting") return table([["選手"], ["PA", true], ["AB", true], ["H", true], ["R", true], ["RBI", true], ["BB", true], ["SO", true]], rows.map((r) => rowHtml([playerLink(player(r.player_id)), r.pa, r.ab, r.hits, r.runs, r.rbi, r.bb, r.so], [1, 2, 3, 4, 5, 6, 7])));
  if (kind === "pitching") return table([["投手"], ["IP", true], ["ER", true], ["H", true], ["BB", true], ["K", true]], rows.map((r) => rowHtml([playerLink(player(r.player_id)), `${Math.floor(r.outs / 3)}.${r.outs % 3}`, r.earned_runs, r.hits, r.bb, r.so], [1, 2, 3, 4, 5])));
  return table([["選手"], ["PO", true], ["A", true], ["E", true], ["守備機會", true], ["FP", true]], rows.map((r) => rowHtml([playerLink(player(r.player_id)), r.po, r.assists, r.errors, r.chances, fmt(rate(r.po + r.assists, r.chances), 3)], [1, 2, 3, 4, 5])));
}
function renderGame(id) {
  const item = game(id);
  if (!item) return `<div class="empty">找不到這場比賽。<a href="#home">返回球隊總覽</a></div>`;
  return pageHead("GAME BOX", item.matchup, `${item.date} · ${item.event} · ${item.venue}`) +
    cards([["虎霸", item.team_runs ?? "—", "得分"], ["對手", item.opponent_runs ?? "—", "得分"], ["結果", item.result === "W" ? "勝" : item.result === "L" ? "敗" : item.result === "T" ? "和" : "未完成", "依對戰組合與比分判定"], ["攻守紀錄", `${db.batting.filter((r) => r.game_id === id).length} / ${db.pitching.filter((r) => r.game_id === id).length} / ${db.fielding.filter((r) => r.game_id === id).length}`, "打擊 / 投球 / 守備筆數"]]) +
    section("打擊", "逐場紀錄", gameRows("batting", id)) + section("投球", "逐場紀錄", gameRows("pitching", id)) + section("守備", "逐場紀錄", gameRows("fielding", id));
}

function renderPlayers() {
  const q = state.search.trim().toLowerCase();
  const people = db.players.filter((item) => !q || item.name.toLowerCase().includes(q) || item.jersey.includes(q));
  return pageHead("ROSTER", "選手名單", "從打擊、投球與守備三個面向查看每位選手。") +
    `<div class="toolbar"><input id="player-search" class="search" type="search" placeholder="搜尋姓名或背號" value="${esc(state.search)}" aria-label="搜尋姓名或背號"><span class="muted">${people.length} 位選手</span></div>` +
    `<div class="player-grid">${people.map((item) => `<a class="player-card" href="#player/${encodeURIComponent(item.id)}"><span class="jersey">${esc(item.jersey)}</span><span><strong>${esc(item.name)}</strong><small>打席 ${batting(bRows(item.id)).pa} · 投球 ${pitching(pRows(item.id)).outs} 出局 · 守備 ${fielding(fRows(item.id)).games} 場</small></span></a>`).join("")}</div>`;
}

function tabButtons(name, selected, options) { return `<div class="tabs">${options.map(([id, label]) => `<button type="button" class="tab ${selected === id ? "active" : ""}" data-${name}="${id}">${label}</button>`).join("")}</div>`; }
function detailRows(kind, id) {
  const rows = records(kind, id).slice().sort((a, b) => game(b.game_id).date.localeCompare(game(a.game_id).date));
  if (kind === "batting") return table([["日期"], ["對手"], ["PA", true], ["AB", true], ["H", true], ["R", true], ["RBI", true], ["BB", true], ["SO", true]], rows.map((r) => rowHtml([esc(game(r.game_id).date), gameLink(game(r.game_id)), r.pa, r.ab, r.hits, r.runs, r.rbi, r.bb, r.so], [2, 3, 4, 5, 6, 7, 8])));
  if (kind === "pitching") return table([["日期"], ["對手"], ["IP", true], ["ER", true], ["H", true], ["BB", true], ["K", true]], rows.map((r) => rowHtml([esc(game(r.game_id).date), gameLink(game(r.game_id)), `${Math.floor(r.outs / 3)}.${r.outs % 3}`, r.earned_runs, r.hits, r.bb, r.so], [2, 3, 4, 5, 6])));
  return table([["日期"], ["對手"], ["PO", true], ["A", true], ["E", true], ["機會", true], ["FP", true]], rows.map((r) => rowHtml([esc(game(r.game_id).date), gameLink(game(r.game_id)), r.po, r.assists, r.errors, r.chances, fmt(rate(r.po + r.assists, r.chances), 3)], [2, 3, 4, 5, 6])));
}
function playerPosition(id) {
  const subject = batting(bRows(id));
  const qualified = db.players.map((item) => batting(bRows(item.id))).filter((s) => s.pa >= 5);
  if (subject.pa < 5 || qualified.length < 3) return '<div class="notice">至少 5 打席才顯示球隊內相對位置；目前樣本不足。</div>';
  const metrics = [["打擊率", "avg"], ["上壘率", "obp"], ["長打率", "slg"], ["OPS", "ops"]];
  return `<div class="position-list">${metrics.map(([label, key]) => {
    const values = qualified.map((s) => s[key]).filter((value) => value != null);
    if (!values.length || subject[key] == null) return "";
    const percent = Math.round(100 * values.filter((value) => value <= subject[key]).length / values.length);
    return `<div class="position-row"><div><span>${label}</span><strong>${fmt(subject[key], 3)}</strong></div><div class="position-track"><span style="width:${percent}%"></span></div><small>高於或持平 ${percent}%</small></div>`;
  }).join("")}</div><p class="micro-note">僅比較目前範圍內至少 5 打席的選手；此百分位不是能力評分。</p>`;
}
function renderPlayer(id) {
  const item = player(id);
  if (!item) return `<div class="empty">找不到這位選手。<a href="#players">返回名單</a></div>`;
  const b = batting(bRows(id)), p = pitching(pRows(id)), f = fielding(fRows(id));
  const tab = state.playerTab;
  const summary = tab === "batting" ? cards([["G", b.games, "打擊出賽"], ["PA", b.pa, "打席"], ["AB", b.ab, "打數"], ["H", b.hits, "安打"], ["AVG", fmt(b.avg, 3), "打擊率"], ["OBP", fmt(b.obp, 3), "上壘率"], ["SLG", fmt(b.slg, 3), "長打率"], ["OPS", fmt(b.ops, 3), "攻擊指數"], ["ISO", fmt(b.iso, 3), "純長打率"], ["BB%", fmt(b.bbPct, 3), "保送率"], ["K%", fmt(b.kPct, 3), "三振率"], ["SB", b.sb, "盜壘"]]) :
    tab === "pitching" ? cards([["G", p.games, "投球出賽"], ["IP", `${Math.floor(p.outs / 3)}.${p.outs % 3}`, `${p.outs} 個出局數`], ["ERA₆", fmt(p.era6, 2), "六局制防禦率"], ["K/6", fmt(p.kPer6, 2), "每六局三振"], ["BB/6", fmt(p.bbPer6, 2), "每六局保送"], ["K/BB", fmt(p.kbb, 2), "三振保送比"], ["WHIP", fmt(p.whip, 2), "每局被上壘率"], ["FIP₆*", fmt(p.fip6, 2), "需要完整被全壘打數"]]) :
    cards([["守備出賽", f.games, "有紀錄場次"], ["刺殺 / 助殺", `${f.po} / ${f.assists}`, `${f.chances} 次守備機會`], ["失誤", f.errors, `傳球 ${f.throw_errors} / 飛球 ${f.fly_errors}`], ["守備率", fmt(f.fp, 3), "零守備機會不計算"]]);
  return `<div class="profile-head"><div class="profile-number">${esc(item.jersey)}</div><div><div class="kicker">PLAYER PROFILE · ${esc(state.season === "all" ? "全部賽季" : state.season)}</div><h1>${esc(item.name)}</h1><p>選定範圍內的個人成績與逐場紀錄</p></div><a class="profile-compare" href="#compare">前往選手比較 →</a></div>` +
    tabButtons("player-tab", tab, [["batting", "打擊"], ["pitching", "投球"], ["fielding", "守備"]]) + summary +
    (tab === "batting" ? `<div class="dashboard-grid profile-analysis"><section class="panel"><div class="section-head"><div><div class="kicker">GAME BY GAME</div><h2>個人打擊趨勢</h2></div></div>${trendChart(battingTrend(id), item.name + "累積打擊趨勢")}</section><section class="panel"><div class="section-head"><div><div class="kicker">TEAM POSITION</div><h2>球隊內相對位置</h2></div></div>${playerPosition(id)}</section></div>` : "") +
    section("逐場紀錄", tab === "fielding" ? "守備資料目前僅涵蓋已登錄場次" : "以比賽日期排列", detailRows(tab, id));
}

const compareConfig = {
  batting: [["G", "games", 0], ["打席", "pa", 0], ["安打", "hits", 0], ["打擊率", "avg", 3], ["上壘率", "obp", 3], ["長打率", "slg", 3], ["OPS", "ops", 3], ["ISO", "iso", 3], ["保送率", "bbPct", 3], ["三振率", "kPct", 3]],
  pitching: [["G", "games", 0], ["投球出局數", "outs", 0], ["自責分", "earned_runs", 0], ["三振", "so", 0], ["保送", "bb", 0], ["ERA₆", "era6", 2], ["WHIP", "whip", 2], ["K/BB", "kbb", 2]],
  fielding: [["G", "games", 0], ["守備機會", "chances", 0], ["刺殺", "po", 0], ["助殺", "assists", 0], ["失誤", "errors", 0], ["守備率", "fp", 3]],
};
function comparisonVisual(ids, tab) {
  if (ids.length < 2) return "";
  const metrics = tab === "batting" ? [["打擊率", "avg"], ["上壘率", "obp"], ["長打率", "slg"], ["OPS", "ops"]] : tab === "pitching" ? [["K/6", "kPer6"], ["BB/6", "bbPer6"], ["K/BB", "kbb"], ["WHIP", "whip"], ["ERA₆", "era6"]] : [["守備率", "fp"], ["刺殺", "po"], ["助殺", "assists"], ["失誤", "errors"]];
  const calc = (id) => tab === "batting" ? batting(bRows(id)) : tab === "pitching" ? pitching(pRows(id)) : fielding(fRows(id));
  const title = tab === "batting" ? "打擊輪廓" : tab === "pitching" ? "投球輪廓" : "守備輪廓";
  const note = tab === "pitching" ? "橫條表示本組相對數值；ERA₆、WHIP、BB/6 越低越好。" : tab === "fielding" ? "橫條表示本組相對數值；失誤越低越好，守備率需併看守備機會。" : "各指標的長條以本組最高值為基準。";
  return `<section class="section"><div class="section-head"><h2>${title}</h2><p>${note}</p></div><div class="comparison-visual">${metrics.map(([label, field]) => {
    const values = ids.map((id) => calc(id)[field]);
    const max = Math.max(0, ...values.filter((value) => value != null));
    return `<div class="comparison-metric"><h3>${label}</h3>${ids.map((id, index) => `<div class="comparison-player"><span>${esc(player(id).name)}</span><div class="comparison-track"><i class="series-${index}" style="width:${values[index] == null || max === 0 ? 0 : Math.round(values[index] / max * 100)}%"></i></div><strong>${fmt(values[index], 3)}</strong></div>`).join("")}</div>`;
  }).join("")}</div></section>`;
}
function renderCompare() {
  if (!state.compareIds.length) state.compareIds = db.players.map((item) => ({ id: item.id, pa: batting(bRows(item.id)).pa })).sort((a, b) => b.pa - a.pa).slice(0, 2).map((item) => item.id);
  const ids = state.compareIds.filter(Boolean).filter((id, index, list) => list.indexOf(id) === index).slice(0, 4);
  const tab = state.compareTab;
  const calc = (id) => tab === "batting" ? batting(bRows(id)) : tab === "pitching" ? pitching(pRows(id)) : fielding(fRows(id));
  const select = (slot) => `<label>選手 ${slot + 1}<select class="control compare-select" data-slot="${slot}"><option value="">${slot < 2 ? "請選擇" : "不比較"}</option>${db.players.map((item) => `<option value="${esc(item.id)}" ${state.compareIds[slot] === item.id ? "selected" : ""}>#${esc(item.jersey)} ${esc(item.name)}</option>`).join("")}</select></label>`;
  const rows = compareConfig[tab].map(([label, field, digits]) => rowHtml([esc(label), ...ids.map((id) => fmt(calc(id)[field], digits))], ids.map((_, i) => i + 1)));
  const head = [["指標"], ...ids.map((id) => [player(id).name, true])];
  const fieldingCoverage = new Set(fRows().map((row) => row.game_id)).size;
  const note = tab === "fielding" ? `<div class="notice">目前範圍的守備資料涵蓋 ${fieldingCoverage} 場；守備率請併看守備機會數。</div>` : tab === "pitching" ? '<div class="notice">ERA₆、WHIP 等比率請併看投球出局數；零分母顯示「—」。</div>' : '<div class="notice">打擊比率請併看打席與打數；少量打席不代表穩定能力。</div>';
  return pageHead("COMPARE", "選手比較", "以同一資料範圍比較 2–4 位選手；原始數量與比率並列呈現。") +
    `<div class="panel"><h3>選擇選手</h3><div class="compare-picks">${[0, 1, 2, 3].map(select).join("")}</div></div>` +
    tabButtons("compare-tab", tab, [["batting", "打擊"], ["pitching", "投球"], ["fielding", "守備"]]) + note +
    comparisonVisual(ids, tab) + section("指標對照", "同賽季、同賽事、同日期與對手範圍", table(head, rows));
}

const leaderColumns = {
  batting: [["G", "games", 0], ["PA", "pa", 0], ["AB", "ab", 0], ["H", "hits", 0], ["BB", "bb", 0], ["SB", "sb", 0], ["RBI", "rbi", 0], ["AVG", "avg", 3], ["OBP", "obp", 3], ["SLG", "slg", 3], ["OPS", "ops", 3], ["ISO", "iso", 3], ["BB%", "bbPct", 3], ["K%", "kPct", 3]],
  pitching: [["G", "games", 0], ["勝", "wins", 0], ["敗", "losses", 0], ["IP", "ip", 0], ["投球出局數", "outs", 0], ["三振", "so", 0], ["保送", "bb", 0], ["K/6", "kPer6", 2], ["BB/6", "bbPer6", 2], ["K/BB", "kbb", 2], ["WHIP", "whip", 2], ["ERA₆", "era6", 2], ["FIP₆*", "fip6", 2]],
  fielding: [["G", "games", 0], ["守備機會", "chances", 0], ["刺殺", "po", 0], ["助殺", "assists", 0], ["失誤", "errors", 0], ["守備率", "fp", 3]],
};
const leaderValue = (stats, field) => field === "ip" ? stats.outs : stats[field];
const leaderFormat = (stats, field, digits) => field === "ip" ? `${Math.floor(stats.outs / 3)}.${stats.outs % 3}` : fmt(stats[field], digits);
function renderLeaders() {
  const tab = state.leaderTab, columns = leaderColumns[tab], sort = state.leaderSort[tab];
  const minimumIp = qualificationGames();
  const calc = (id) => tab === "batting" ? batting(bRows(id)) : tab === "pitching" ? pitching(pRows(id)) : fielding(fRows(id));
  const people = db.players.map((item) => ({ item, s: calc(item.id) })).filter(({ s }) => tab === "batting" ? s.pa >= state.minPa && s.pa > 0 : tab === "pitching" ? s.games > 0 && s.outs >= minimumIp * 3 : s.games > 0);
  people.sort((a, b) => {
    const av = leaderValue(a.s, sort.field), bv = leaderValue(b.s, sort.field);
    if (av == null && bv == null) return a.item.name.localeCompare(b.item.name, "zh-Hant");
    if (av == null) return 1;
    if (bv == null) return -1;
    return (sort.direction === "asc" ? av - bv : bv - av) || a.item.name.localeCompare(b.item.name, "zh-Hant");
  });
  const headers = `<th class="num">排名</th><th>選手</th>${columns.map(([label, field]) => `<th class="num" aria-sort="${sort.field === field ? sort.direction === "asc" ? "ascending" : "descending" : "none"}"><button type="button" class="sort-button ${sort.field === field ? "selected" : ""}" data-leader-sort="${field}" aria-label="依 ${label} 排序">${label}<span aria-hidden="true">${sort.field === field ? sort.direction === "asc" ? " ↑" : " ↓" : " ↕"}</span></button></th>`).join("")}`;
  const rows = people.map(({ item, s }, index) => `<tr><td class="num">${index + 1}</td><td>${playerLink(item)}</td>${columns.map(([, field, digits]) => `<td class="num">${leaderFormat(s, field, digits)}</td>`).join("")}</tr>`).join("");
  const leaderTable = `<div class="table-wrap leaderboard-wrap"><table><thead><tr>${headers}</tr></thead><tbody>${rows || `<tr><td colspan="${columns.length + 2}" class="muted">此時間區間沒有符合條件的紀錄</td></tr>`}</tbody></table></div>`;
  return pageHead("LEADERS", "成績排行榜", "所有比率由篩選範圍的原始紀錄加總計算。") +
    tabButtons("leader-tab", tab, [["batting", "打擊"], ["pitching", "投球"], ["fielding", "守備"]]) +
    `<div class="toolbar"><span class="muted">點選欄名即可排序；再點一次可切換升冪／降冪。</span>${tab === "batting" ? `<label>最低打席 <select id="min-pa" class="control">${[0, 5, 10, 20].map((n) => `<option value="${n}" ${n === state.minPa ? "selected" : ""}>${n}</option>`).join("")}</select></label>` : ""}</div>` +
    (tab === "fielding" ? `<div class="notice">目前範圍的守備資料涵蓋 ${new Set(fRows().map((row) => row.game_id)).size} 場；排名僅呈現現有登錄結果。</div>` : "") +
    (tab === "pitching" ? `<div class="notice">入榜門檻：至少 ${minimumIp} IP（${minimumIp * 3} 個投球出局數），對應本範圍球隊已完成 ${minimumIp} 場。${people.length ? "" : "目前沒有投手達到此門檻。"}</div>` : "") +
    section(`${tab === "batting" ? "打擊" : tab === "pitching" ? "投球" : "守備"}成績`, `${people.length} 位符合目前範圍`, leaderTable) +
    (tab === "pitching" ? '<p class="micro-note">IP 的小數位代表出局數：.1 是 1 局加 1 個出局數、.2 是 1 局加 2 個出局數。被全壘打欄未填時，FIP₆* 顯示「—」。</p>' : "");
}
function renderDataMethods() {
  const items = [["AVG · 打擊率", "安打 ÷ 打數"], ["OBP · 上壘率", "（安打＋四壞＋觸身球）÷（打數＋四壞＋觸身球＋高飛犧牲打）"], ["SLG · 長打率", "壘打數 ÷ 打數；壘打數＝一安＋2×二安＋3×三安＋4×全壘打"], ["OPS", "上壘率＋長打率"], ["ISO · 純長打率", "長打率－打擊率"], ["BB% · 保送率", "四壞 ÷ 打席"], ["K% · 三振率", "三振 ÷ 打席"], ["ERA₆ · 六局制防禦率", "自責分 × 18 ÷ 投球出局數"], ["K/6", "三振 × 18 ÷ 投球出局數"], ["BB/6", "保送 × 18 ÷ 投球出局數"], ["K/BB", "三振 ÷ 保送"], ["WHIP", "（被安打＋保送）× 3 ÷ 投球出局數"], ["FIP₆*", "（13×被全壘打＋3×（保送＋觸身球）－2×三振）×2 ÷ 投球出局數＋2.07；六局尺度。2.07 為常用標準常數 3.10 換算，未依本聯盟校準。"]];
  return pageHead("DATA & METRICS", "資料指標說明", "查看網站更新日期、資料處理流程、統計公式與資料涵蓋限制。") +
    section("最近更新", "成功驗證並發布的日期", `<div class="panel update-date"><span class="kicker">LAST UPDATED</span><strong>${esc(db.last_updated || "—")}</strong><small>網站與數據最近一次成功更新</small></div><div class="data-flow"><div><span>01</span><strong>更新資料</strong><p>更新完整的攻守紀錄表。</p></div><div><span>02</span><strong>自動驗證</strong><p>檢查欄位、重複紀錄與比分勝敗。</p></div><div><span>03</span><strong>公開發布</strong><p>通過檢查後重算指標並更新網站。</p></div></div><p class="micro-note">網站程式或成績資料更新，並成功通過驗證與發布後，日期會自動更新。</p>`) +
    section("排行資格", "依目前選取範圍的已完成球隊場次調整。", '<div class="panel"><p>首頁所有「打擊領先者」需至少每隊賽一個打席：PA ≥ 球隊場次。投球排行榜需至少每隊賽一局：IP ≥ 球隊場次，以投球出局數 ≥ 球隊場次 × 3 判斷。例如 7 場時，打擊需至少 7 PA，投球需至少 7.0 IP（21 個出局數）；6.2 IP 尚未達標。</p><p>符合門檻且同一指標並列第一的打者會全部列出。切換賽季、賽事、時間區間或對手時，場次、門檻與成績同步調整；尚未完成的賽事不計入門檻。</p></div>') +
    section("統計指標", "所有比率依目前選取的逐場原始數據加總後重算；零分母顯示「—」。", `<div class="method-grid">${items.map(([name, description]) => `<div class="metric-block"><strong>${esc(name)}</strong><span>${esc(description)}</span></div>`).join("")}</div>`) +
    section("資料涵蓋與限制", "閱讀分析時請一併留意", `<div class="panel"><p>打擊、投球、守備明細都是「一位選手、一場比賽、一列」。完整資料的守備紀錄涵蓋 ${new Set(db.fielding.map((row) => row.game_id)).size} 場；沒有守備紀錄不代表沒有出賽。選手比較與排行榜只代表目前選取的賽季、時間區間與對手範圍。</p><p>目前被全壘打欄位未填，所以 FIP₆* 暫不顯示。補齊逐場被全壘打數後即可計算；常數 2.07 尚未以虎霸所屬聯盟平均 ERA 校準。</p><p>比分依對戰組合中「虎霸」的位置判定左右得分；勝敗與比分不一致時，資料建置會失敗，公開網站保留上一個版本。</p></div>`);
}

function updateFilters() {
  const seasons = [...new Set(db.games.map((item) => item.season))].sort().reverse();
  const dates = db.games.map((item) => item.date).sort();
  $("#season-filter").innerHTML = `<option value="all">全部賽季</option>${seasons.map((year) => `<option value="${year}" ${state.season === year ? "selected" : ""}>${year}</option>`).join("")}`;
  for (const [selector, value] of [["#start-date", state.startDate], ["#end-date", state.endDate]]) {
    const input = $(selector);
    input.min = dates[0] || "";
    input.max = dates.at(-1) || "";
    input.value = value;
  }
  const events = [...new Set(db.games.filter((item) => state.season === "all" || item.season === state.season).map((item) => item.event))].sort();
  if (state.event !== "all" && !events.includes(state.event)) state.event = "all";
  $("#event-filter").innerHTML = `<option value="all">全部賽事</option>${events.map((event) => `<option value="${esc(event)}" ${state.event === event ? "selected" : ""}>${esc(event)}</option>`).join("")}`;
  const opponents = [...new Set(db.games.filter((item) => (state.season === "all" || item.season === state.season) && (state.event === "all" || item.event === state.event)).map((item) => item.opponent))].sort();
  if (state.opponent !== "all" && !opponents.includes(state.opponent)) state.opponent = "all";
  $("#opponent-filter").innerHTML = `<option value="all">全部對手</option>${opponents.map((name) => `<option value="${esc(name)}" ${state.opponent === name ? "selected" : ""}>${esc(name)}</option>`).join("")}`;
  $("#scope-note").textContent = `${state.startDate} 至 ${state.endDate} · ${selectedGames().length} 場比賽`;
}
function render() {
  if (!db) return;
  updateFilters();
  const route = decodeURIComponent(location.hash.slice(1) || "home");
  const [pageName, ...idParts] = route.split("/");
  const id = idParts.join("/");
  const views = { home: renderHome, games: renderHome, players: renderPlayers, compare: renderCompare, leaders: renderLeaders, season: renderHome, data: renderDataMethods, methods: renderDataMethods, "data-methods": renderDataMethods };
  $("#app").innerHTML = pageName === "player" ? renderPlayer(id) : pageName === "game" ? renderGame(id) : (views[pageName] || renderHome)();
  const activeNav = pageName === "player" ? "players" : ["game", "games", "season"].includes(pageName) ? "home" : ["data", "methods"].includes(pageName) ? "data-methods" : pageName;
  document.querySelectorAll("[data-nav]").forEach((link) => {
    const active = link.dataset.nav === activeNav;
    link.classList.toggle("active", active);
    if (active) link.setAttribute("aria-current", "page");
    else link.removeAttribute("aria-current");
  });
}
document.addEventListener("change", (event) => {
  const el = event.target;
  if (el.id === "season-filter") state.season = el.value;
  else if (el.id === "event-filter") state.event = el.value;
  else if (el.id === "opponent-filter") state.opponent = el.value;
  else if (el.id === "start-date") { state.startDate = el.value || el.min; if (state.endDate && state.startDate > state.endDate) state.endDate = state.startDate; }
  else if (el.id === "end-date") { state.endDate = el.value || el.max; if (state.startDate && state.endDate < state.startDate) state.startDate = state.endDate; }
  else if (el.id === "min-pa") state.minPa = Number(el.value);
  else if (el.classList.contains("compare-select")) state.compareIds[Number(el.dataset.slot)] = el.value;
  else return;
  render();
});
document.addEventListener("input", (event) => { if (event.target.id === "player-search") { state.search = event.target.value; const value = state.search; render(); const input = $("#player-search"); input.focus(); input.setSelectionRange(value.length, value.length); } });
document.addEventListener("click", (event) => {
  if (event.target.closest("#reset-dates")) {
    const dates = db.games.map((item) => item.date).sort();
    state.startDate = dates[0] || ""; state.endDate = dates.at(-1) || "";
    render(); return;
  }
  const sorter = event.target.closest("[data-leader-sort]");
  if (sorter) {
    const current = state.leaderSort[state.leaderTab], field = sorter.dataset.leaderSort;
    current.direction = current.field === field ? current.direction === "asc" ? "desc" : "asc" : ["era6", "fip6", "whip", "bbPer6", "losses", "errors"].includes(field) ? "asc" : "desc";
    current.field = field;
    render(); return;
  }
  const tab = event.target.closest("[data-player-tab],[data-compare-tab],[data-leader-tab]");
  if (!tab) return;
  if (tab.dataset.playerTab) state.playerTab = tab.dataset.playerTab;
  if (tab.dataset.compareTab) state.compareTab = tab.dataset.compareTab;
  if (tab.dataset.leaderTab) state.leaderTab = tab.dataset.leaderTab;
  render();
});
window.addEventListener("hashchange", () => { render(); window.scrollTo({ top: 0, behavior: "instant" }); });
fetch("data.json").then((response) => { if (!response.ok) throw new Error(`HTTP ${response.status}`); return response.json(); }).then((data) => { db = data; const dates = data.games.map((item) => item.date).sort(); state.startDate = dates[0] || ""; state.endDate = dates.at(-1) || ""; render(); }).catch((error) => { $("#app").innerHTML = `<div class="notice">無法讀取成績資料：${esc(error.message)}。請確認資料建置已完成。</div>`; });
