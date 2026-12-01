// Purpose: Render the public baseball dashboard from validated static data.
// Input: data.json generated from the Excel workbook.
// Output: Interactive team, game, player, comparison, and leaderboard views.
// Dependencies: Modern browser APIs only.
// Example: Open index.html through a local web server or GitHub Pages.

let db;
const state = { season: "all", opponent: "all", playerTab: "batting", compareTab: "batting", leaderTab: "batting", leaderMetric: "ops", minPa: 0, search: "", compareIds: [] };
const $ = (selector) => document.querySelector(selector);
const esc = (value) => String(value ?? "").replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[char]);
const fmt = (value, digits = 0) => value == null || !Number.isFinite(value) ? "—" : digits ? value.toFixed(digits).replace(/^0\./, ".") : String(value);
const rate = (top, bottom) => bottom > 0 ? top / bottom : null;
const sum = (rows, field) => rows.reduce((total, row) => total + (row[field] || 0), 0);
const player = (id) => db.players.find((item) => item.id === id);
const game = (id) => db.games.find((item) => item.id === id);
const playerLink = (item) => `<a href="#player/${encodeURIComponent(item.id)}">${esc(item.name)}</a>`;
const gameLink = (item) => `<a href="#game/${encodeURIComponent(item.id)}">${esc(item.opponent)}</a>`;
const statusBadge = (item) => item.status === "scheduled" ? '<span class="badge future">未完成</span>' : `<span class="badge ${item.result === "W" ? "win" : "loss"}">${item.result === "W" ? "勝" : item.result === "L" ? "敗" : "和"}</span>`;
const score = (item) => item.status === "completed" ? `<span class="score">${item.team_runs} : ${item.opponent_runs}</span>` : "—";
const gSet = () => new Set(db.games.filter((item) => (state.season === "all" || item.season === state.season) && (state.opponent === "all" || item.opponent === state.opponent)).map((item) => item.id));
const selectedGames = () => db.games.filter((item) => gSet().has(item.id)).sort((a, b) => a.date.localeCompare(b.date));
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
  s.kbb = rate(s.so, s.bb); s.kPer6 = rate(s.so * 18, s.outs);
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

function renderHome() {
  const games = selectedGames(), complete = games.filter((item) => item.status === "completed");
  const b = batting(bRows()), p = pitching(pRows()), f = fielding(fRows());
  const wins = complete.filter((item) => item.result === "W").length, losses = complete.filter((item) => item.result === "L").length;
  const gameRows = [...games].reverse().map((item) => rowHtml([esc(item.date), gameLink(item), score(item), statusBadge(item), esc(item.venue)], [2]));
  const recent = table([["日期"], ["對手"], ["虎霸 : 對手", true], ["結果"], ["地點"]], gameRows);
  const coverage = new Set(fRows().map((row) => row.game_id)).size;
  const top = db.players.map((item) => ({ item, s: batting(bRows(item.id)) })).filter(({ s }) => s.pa > 0).sort((a, b) => (b.s.ops ?? -1) - (a.s.ops ?? -1)).slice(0, 5);
  const leaders = table([["選手"], ["PA", true], ["H", true], ["OPS", true]], top.map(({ item, s }) => rowHtml([playerLink(item), s.pa, s.hits, fmt(s.ops, 3)], [1, 2, 3])));
  return `<div class="hero"><div class="hero-main"><div class="kicker">TIGER OB / SEASON ${esc(state.season === "all" ? "ALL" : state.season)}</div><h1>把每場比賽，<br>累積成球隊的故事。</h1><p>從完整紀錄追蹤虎霸的打擊、投球與守備。所有數值由目前公開的 Excel 重新整理計算。</p></div><div class="hero-side"><div>已完成比賽 · 勝敗</div><div class="big-record">${wins}<small>–</small>${losses}</div><small>${complete.length} 場已完成 · ${games.length - complete.length} 場未完成</small></div></div>` +
    cards([["團隊 OPS", fmt(b.ops, 3), `AVG ${fmt(b.avg, 3)} / OBP ${fmt(b.obp, 3)}`], ["團隊 ERA₆", fmt(p.era6, 2), `${p.outs} 個投球出局數`], ["團隊守備率", fmt(f.fp, 3), `目前涵蓋 ${coverage} 場`], ["得失分差", complete.length ? fmt(sum(complete, "team_runs") - sum(complete, "opponent_runs")) : "—", `得 ${sum(complete, "team_runs")} / 失 ${sum(complete, "opponent_runs")}`]]) +
    section("逐場賽事", "依球隊比分呈現", recent) + section("打擊領先者", "目前範圍 · 依 OPS 排列；樣本少時請併看打席數", leaders);
}

function renderGames() {
  const games = selectedGames();
  return pageHead("GAMES", "比賽中心", "查看每場對戰、結果和個人攻守紀錄。") +
    table([["日期"], ["對戰組合"], ["虎霸 : 對手", true], ["結果"], ["地點"], ["明細"]], games.map((item) => rowHtml([esc(item.date), esc(item.matchup), score(item), statusBadge(item), esc(item.venue), `<a href="#game/${encodeURIComponent(item.id)}">查看紀錄 →</a>`], [2])));
}

function gameRows(kind, gameId) {
  const rows = db[kind].filter((item) => item.game_id === gameId);
  if (kind === "batting") return table([["選手"], ["PA", true], ["AB", true], ["H", true], ["R", true], ["RBI", true], ["BB", true], ["SO", true]], rows.map((r) => rowHtml([playerLink(player(r.player_id)), r.pa, r.ab, r.hits, r.runs, r.rbi, r.bb, r.so], [1, 2, 3, 4, 5, 6, 7])));
  if (kind === "pitching") return table([["投手"], ["IP", true], ["ER", true], ["H", true], ["BB", true], ["K", true]], rows.map((r) => rowHtml([playerLink(player(r.player_id)), `${Math.floor(r.outs / 3)}.${r.outs % 3}`, r.earned_runs, r.hits, r.bb, r.so], [1, 2, 3, 4, 5])));
  return table([["選手"], ["PO", true], ["A", true], ["E", true], ["守備機會", true], ["FP", true]], rows.map((r) => rowHtml([playerLink(player(r.player_id)), r.po, r.assists, r.errors, r.chances, fmt(rate(r.po + r.assists, r.chances), 3)], [1, 2, 3, 4, 5])));
}
function renderGame(id) {
  const item = game(id);
  if (!item) return `<div class="empty">找不到這場比賽。<a href="#games">返回比賽列表</a></div>`;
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
function renderPlayer(id) {
  const item = player(id);
  if (!item) return `<div class="empty">找不到這位選手。<a href="#players">返回名單</a></div>`;
  const b = batting(bRows(id)), p = pitching(pRows(id)), f = fielding(fRows(id));
  const tab = state.playerTab;
  const summary = tab === "batting" ? cards([["打席", b.pa, `${b.games} 場`], ["安打", b.hits, `${b.ab} 打數`], ["打擊率", fmt(b.avg, 3), `上壘率 ${fmt(b.obp, 3)}`], ["OPS", fmt(b.ops, 3), `ISO ${fmt(b.iso, 3)}`]]) :
    tab === "pitching" ? cards([["出賽", p.games, `${p.outs} 個出局數`], ["ERA₆", fmt(p.era6, 2), `${p.earned_runs} 自責分`], ["三振", p.so, `保送 ${p.bb}`], ["WHIP", fmt(p.whip, 2), `K/BB ${fmt(p.kbb, 2)}`]]) :
    cards([["守備出賽", f.games, "有紀錄場次"], ["刺殺 / 助殺", `${f.po} / ${f.assists}`, `${f.chances} 次守備機會`], ["失誤", f.errors, `傳球 ${f.throw_errors} / 飛球 ${f.fly_errors}`], ["守備率", fmt(f.fp, 3), "零守備機會不計算"]]);
  return pageHead(`PLAYER / #${item.jersey}`, item.name, "選定範圍內的個人成績與逐場紀錄。") +
    tabButtons("player-tab", tab, [["batting", "打擊"], ["pitching", "投球"], ["fielding", "守備"]]) + summary +
    section("逐場紀錄", tab === "fielding" ? "守備資料目前僅涵蓋已登錄場次" : "以比賽日期排列", detailRows(tab, id));
}

const compareConfig = {
  batting: [["打席", "pa", 0], ["安打", "hits", 0], ["打擊率", "avg", 3], ["上壘率", "obp", 3], ["長打率", "slg", 3], ["OPS", "ops", 3], ["ISO", "iso", 3], ["保送率", "bbPct", 3], ["三振率", "kPct", 3]],
  pitching: [["投球出局數", "outs", 0], ["自責分", "earned_runs", 0], ["三振", "so", 0], ["保送", "bb", 0], ["ERA₆", "era6", 2], ["WHIP", "whip", 2], ["K/BB", "kbb", 2]],
  fielding: [["出賽", "games", 0], ["守備機會", "chances", 0], ["刺殺", "po", 0], ["助殺", "assists", 0], ["失誤", "errors", 0], ["守備率", "fp", 3]],
};
function renderCompare() {
  if (!state.compareIds.length) state.compareIds = db.players.map((item) => item.id).slice(0, 2);
  const ids = state.compareIds.filter(Boolean).filter((id, index, list) => list.indexOf(id) === index).slice(0, 4);
  const tab = state.compareTab;
  const calc = (id) => tab === "batting" ? batting(bRows(id)) : tab === "pitching" ? pitching(pRows(id)) : fielding(fRows(id));
  const select = (slot) => `<label>選手 ${slot + 1}<select class="control compare-select" data-slot="${slot}"><option value="">${slot < 2 ? "請選擇" : "不比較"}</option>${db.players.map((item) => `<option value="${esc(item.id)}" ${state.compareIds[slot] === item.id ? "selected" : ""}>#${esc(item.jersey)} ${esc(item.name)}</option>`).join("")}</select></label>`;
  const rows = compareConfig[tab].map(([label, field, digits]) => rowHtml([esc(label), ...ids.map((id) => fmt(calc(id)[field], digits))], ids.map((_, i) => i + 1)));
  const head = [["指標"], ...ids.map((id) => [player(id).name, true])];
  const note = tab === "fielding" ? '<div class="notice">目前守備資料僅涵蓋 1 場；守備率請併看守備機會數。</div>' : tab === "pitching" ? '<div class="notice">ERA₆、WHIP 等比率請併看投球出局數；零分母顯示「—」。</div>' : '<div class="notice">打擊比率請併看打席與打數；少量打席不代表穩定能力。</div>';
  return pageHead("COMPARE", "選手比較", "以同一資料範圍比較 2–4 位選手；原始數量與比率並列呈現。") +
    `<div class="panel"><h3>選擇選手</h3><div class="compare-picks">${[0, 1, 2, 3].map(select).join("")}</div></div>` +
    tabButtons("compare-tab", tab, [["batting", "打擊"], ["pitching", "投球"], ["fielding", "守備"]]) + note + section("指標對照", "同賽季、同對手範圍", table(head, rows));
}

const leaderOptions = { batting: [["OPS", "ops", 3], ["AVG", "avg", 3], ["OBP", "obp", 3], ["安打", "hits", 0], ["打點", "rbi", 0], ["全壘打", "hr", 0], ["盜壘", "sb", 0]], pitching: [["ERA₆", "era6", 2], ["三振", "so", 0], ["WHIP", "whip", 2], ["投球出局數", "outs", 0]], fielding: [["守備率", "fp", 3], ["刺殺", "po", 0], ["助殺", "assists", 0], ["失誤", "errors", 0]] };
function renderLeaders() {
  const tab = state.leaderTab, opts = leaderOptions[tab];
  if (!opts.some((item) => item[1] === state.leaderMetric)) state.leaderMetric = opts[0][1];
  const [label, metric, digits] = opts.find((item) => item[1] === state.leaderMetric);
  const calc = (id) => tab === "batting" ? batting(bRows(id)) : tab === "pitching" ? pitching(pRows(id)) : fielding(fRows(id));
  const people = db.players.map((item) => ({ item, s: calc(item.id) })).filter(({ s }) => tab === "batting" ? s.pa >= state.minPa && s.pa > 0 : tab === "pitching" ? s.outs > 0 : s.games > 0);
  people.sort((a, b) => metric === "era6" || metric === "whip" || metric === "errors" ? (a.s[metric] ?? Infinity) - (b.s[metric] ?? Infinity) : (b.s[metric] ?? -Infinity) - (a.s[metric] ?? -Infinity));
  return pageHead("LEADERS", "成績排行榜", "所有比率由篩選範圍的原始紀錄加總計算。") +
    tabButtons("leader-tab", tab, [["batting", "打擊"], ["pitching", "投球"], ["fielding", "守備"]]) +
    `<div class="toolbar"><label>排名指標 <select id="leader-metric" class="control">${opts.map(([name, key]) => `<option value="${key}" ${key === metric ? "selected" : ""}>${name}</option>`).join("")}</select></label>${tab === "batting" ? `<label>最低打席 <select id="min-pa" class="control">${[0, 5, 10, 20].map((n) => `<option value="${n}" ${n === state.minPa ? "selected" : ""}>${n}</option>`).join("")}</select></label>` : ""}</div>` +
    (tab === "fielding" ? '<div class="notice">守備僅有 1 場紀錄，排名僅呈現現有登錄結果。</div>' : "") +
    section(`${label} 排名`, `${people.length} 位符合目前範圍`, table([["排名", true], ["選手"], [label, true], [tab === "batting" ? "PA" : tab === "pitching" ? "出局數" : "守備機會", true]], people.map(({ item, s }, index) => rowHtml([index + 1, playerLink(item), fmt(s[metric], digits), tab === "batting" ? s.pa : tab === "pitching" ? s.outs : s.chances], [0, 2, 3]))));
}

function renderMethods() {
  const items = [["AVG · 打擊率", "安打 ÷ 打數"], ["OBP · 上壘率", "（安打＋四壞＋觸身球）÷（打數＋四壞＋觸身球＋高飛犧牲打）"], ["SLG · 長打率", "壘打數 ÷ 打數；壘打數＝一安＋2×二安＋3×三安＋4×全壘打"], ["OPS / ISO", "OPS＝OBP＋SLG；ISO＝SLG－AVG"], ["BB% / K%", "四壞或三振 ÷ 打席"], ["ERA₆ · 防禦率", "自責分 × 18 ÷ 投球出局數（6 局制）"], ["WHIP", "（被安打＋保送）×3 ÷ 投球出局數"], ["FP · 守備率", "（刺殺＋助殺）÷（刺殺＋助殺＋失誤）"]];
  return pageHead("METHODS", "指標與資料口徑", "本網站由 Excel 原始計數重新計算統計率，零分母顯示「—」。") +
    `<div class="method-grid">${items.map(([name, description]) => `<div class="metric-block"><strong>${esc(name)}</strong><span>${esc(description)}</span></div>`).join("")}</div>` +
    section("資料涵蓋與限制", "閱讀分析時請一併留意", `<div class="panel"><p>打擊、投球、守備明細都是「一位選手、一場比賽、一列」。目前守備表只登錄一場比賽；沒有守備紀錄不代表沒有出賽。選手比較與排行榜只代表目前登錄的資料範圍。</p><p>比分依對戰組合中「虎霸」的位置判定左右得分；勝敗與比分不一致時，資料建置會失敗，公開網站保留上一個版本。</p><p class="muted">來源檔：${esc(db.source)}。原始 Excel 與網站程式碼公開保存在 GitHub 儲存庫。</p></div>`);
}

function updateFilters() {
  const seasons = [...new Set(db.games.map((item) => item.season))].sort().reverse();
  $("#season-filter").innerHTML = `<option value="all">全部賽季</option>${seasons.map((year) => `<option value="${year}" ${state.season === year ? "selected" : ""}>${year}</option>`).join("")}`;
  const opponents = [...new Set(db.games.filter((item) => state.season === "all" || item.season === state.season).map((item) => item.opponent))].sort();
  if (state.opponent !== "all" && !opponents.includes(state.opponent)) state.opponent = "all";
  $("#opponent-filter").innerHTML = `<option value="all">全部對手</option>${opponents.map((name) => `<option value="${esc(name)}" ${state.opponent === name ? "selected" : ""}>${esc(name)}</option>`).join("")}`;
  $("#scope-note").textContent = `${selectedGames().length} 場比賽 · ${db.players.length} 位名單選手`;
}
function render() {
  if (!db) return;
  updateFilters();
  const route = decodeURIComponent(location.hash.slice(1) || "home");
  const [pageName, ...idParts] = route.split("/");
  const id = idParts.join("/");
  const views = { home: renderHome, games: renderGames, players: renderPlayers, compare: renderCompare, leaders: renderLeaders, methods: renderMethods };
  $("#app").innerHTML = pageName === "player" ? renderPlayer(id) : pageName === "game" ? renderGame(id) : (views[pageName] || renderHome)();
  document.querySelectorAll("[data-nav]").forEach((link) => link.classList.toggle("active", link.dataset.nav === (pageName === "player" ? "players" : pageName === "game" ? "games" : pageName)));
}
document.addEventListener("change", (event) => {
  const el = event.target;
  if (el.id === "season-filter") state.season = el.value;
  else if (el.id === "opponent-filter") state.opponent = el.value;
  else if (el.id === "leader-metric") state.leaderMetric = el.value;
  else if (el.id === "min-pa") state.minPa = Number(el.value);
  else if (el.classList.contains("compare-select")) state.compareIds[Number(el.dataset.slot)] = el.value;
  else return;
  render();
});
document.addEventListener("input", (event) => { if (event.target.id === "player-search") { state.search = event.target.value; const value = state.search; render(); const input = $("#player-search"); input.focus(); input.setSelectionRange(value.length, value.length); } });
document.addEventListener("click", (event) => {
  const tab = event.target.closest("[data-player-tab],[data-compare-tab],[data-leader-tab]");
  if (!tab) return;
  if (tab.dataset.playerTab) state.playerTab = tab.dataset.playerTab;
  if (tab.dataset.compareTab) state.compareTab = tab.dataset.compareTab;
  if (tab.dataset.leaderTab) { state.leaderTab = tab.dataset.leaderTab; state.leaderMetric = leaderOptions[state.leaderTab][0][1]; }
  render();
});
window.addEventListener("hashchange", () => { render(); window.scrollTo({ top: 0, behavior: "instant" }); });
fetch("data.json").then((response) => { if (!response.ok) throw new Error(`HTTP ${response.status}`); return response.json(); }).then((data) => { db = data; $("#source-note").textContent = `資料來源：${data.source}`; render(); }).catch((error) => { $("#app").innerHTML = `<div class="notice">無法讀取成績資料：${esc(error.message)}。請確認資料建置已完成。</div>`; });
