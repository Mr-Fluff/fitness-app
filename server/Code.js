// Fitness on Google Sheets: the web app's server side. The Sheet is the database, one tab per kind of thing, so you can
// also read and fix your data right in Sheets. Every write takes the script lock, so two taps at once can't clash.
//
// People: each person has their own private link (?key=…) and sees only their own plans, workouts, sets and custom
// exercises; the exercise library is shared. The owner (whoever ran setup) adds and removes people in the app.

const TABS = {
  People: ["Id", "Name", "Key", "Owner", "Added", "Removed"],
  Exercises: ["Name", "Muscles", "Also works", "Equipment", "Kind", "Logged as", "Yours", "Level", "Force", "Mechanic", "Instructions", "Images"],
  // New columns only ever go on the end, so older Sheets keep lining up (setup adds their headers).
  Plans: ["Plan", "Order", "Exercise", "Sets", "Target", "Rest (s)", "Person", "Superset"],
  Workouts: ["Id", "Name", "Started", "Finished", "Exercises", "Rests (s)", "Person", "Note", "Supersets"],
  Sets: ["Id", "Workout", "Exercise", "Set", "Weight (kg)", "Reps", "Seconds", "Metres", "Logged", "Person", "Type", "RPE", "Client"],
  Body: ["Id", "Person", "Date", "Weight (kg)"],
};

/** The page itself, for whoever's key is in the link. Add it to your phone's home screen from the browser's menu. */
function doGet(e) {
  const person = personByKey_(e && e.parameter && e.parameter.key);
  if (!person) {
    return HtmlService.createHtmlOutput("<p style='font:16px system-ui;padding:2rem'>This link isn't valid (any more). Ask whoever shared Fitness with you for your link.</p>").setTitle("Fitness");
  }
  const page = HtmlService.createTemplateFromFile("Index");
  page.key = person.key;
  // The page uses the same rules as the server (Logic.js), sent along as source rather than written twice.
  page.logic = [cleanSet, cleanExtras, cleanWeight, setScore, prefill, setText, fold, platesFor, warmupsFor, nextWeight, weeksOnGoal].map(String).join("\n");
  return page
    .evaluate()
    .setTitle("Fitness")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * The installable app (a page on GitHub Pages, see the fitness-app repo) calls this with JSON: { key, fn, args }.
 * Same rules as the page served here: the key picks the person, and only the API's functions can be called.
 */
function doPost(e) {
  let out;
  try {
    scriptUrl_();
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    out = { ok: true, value: api(body.key, body.fn, body.args) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out === undefined ? null : out)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Run from the script editor: makes the tabs and their headers, you as the owner (with a link), and the exercise
 * library. Running it again is safe: it refreshes the built-in exercises, keeps everyone's own exercises, plans and
 * history, and gives anything logged before people existed to the owner.
 */
function setup() {
  const book = SpreadsheetApp.getActive();
  for (const [name, header] of Object.entries(TABS)) {
    const sheet = book.getSheetByName(name) || book.insertSheet(name);
    sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  const owner = ownerPerson_();
  // Rows from before people existed belong to the owner.
  for (const tab of ["Plans", "Workouts", "Sets"]) {
    const col = TABS[tab].indexOf("Person") + 1;
    const s = sheet_(tab);
    if (s.getLastRow() < 2) continue;
    const range = s.getRange(2, col, s.getLastRow() - 1, 1);
    range.setValues(range.getValues().map(([v]) => [v || owner.id]));
  }
  const db = JSON.parse(UrlFetchApp.fetch(`${EXERCISE_DB}/dist/exercises.json`).getContentText());
  const own = rows_("Exercises")
    .filter((r) => r.Yours)
    .map((r) => Object.assign(r, { Yours: r.Yours === true || r.Yours === "yes" ? owner.id : r.Yours }));
  const library = buildLibrary(db, LIBRARY);
  renameExercises_(library.renames);
  const builtIn = library.rows.map((r) => [...r.slice(0, 6), "", ...r.slice(6)]);
  const mine = own.map((r) => TABS.Exercises.map((h) => r[h]));
  const all = [...builtIn.filter((b) => !mine.some((m) => fold(m[0]) === fold(b[0]))), ...mine];
  const sheet = sheet_("Exercises");
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, TABS.Exercises.length).clearContent();
  sheet.getRange(2, 1, all.length, TABS.Exercises.length).setValues(all);
  libVersion_(true);
  Logger.log(`${all.length} exercises (${mine.length} people's own). Run myLink for your link.`);
}

/** Run after deploying: the execution log shows your link, and each person's (keep them private). */
function myLink() {
  const url = scriptUrl_();
  if (!/\/exec$/.test(url)) {
    Logger.log(
      "Your links would point at the script's test address (" + url + "), which only works for you in the editor. " +
        "Copy the Web app URL ending in /exec from Deploy → Manage deployments, add it in Project Settings → Script properties " +
        "as EXEC_URL, and run myLink again.",
    );
    return;
  }
  for (const p of people_()) Logger.log(`${p.name}${p.owner ? " (you)" : ""}: ${linkFor_(p)}`);
}

/**
 * When an exercise's name changes (an older list's "Pull-up" is now "Pullups"), plans, workouts and sets follow, so
 * last time's numbers and progress carry on under the one name.
 */
function renameExercises_(renames) {
  if (!Object.keys(renames).length) return;
  const swap = (name) => renames[name] || name;
  for (const [tab, column] of [["Plans", "Exercise"], ["Sets", "Exercise"]]) {
    const col = TABS[tab].indexOf(column) + 1;
    const s = sheet_(tab);
    if (s.getLastRow() < 2) continue;
    const range = s.getRange(2, col, s.getLastRow() - 1, 1);
    range.setValues(range.getValues().map(([v]) => [swap(v)]));
  }
  const w = sheet_("Workouts");
  if (w.getLastRow() >= 2) {
    const col = TABS.Workouts.indexOf("Exercises") + 1;
    const range = w.getRange(2, col, w.getLastRow() - 1, 1);
    range.setValues(range.getValues().map(([v]) => [String(v).split("|").map(swap).join("|")]));
  }
}

// ---------- people and their keys ----------

const newKey_ = () => Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");

function people_() {
  return rows_("People")
    .filter((r) => r.Id && !r.Removed)
    .map((r) => ({ id: String(r.Id), name: String(r.Name), key: String(r.Key), owner: r.Owner === true || r.Owner === "yes" }));
}

function personByKey_(key) {
  if (typeof key !== "string" || key.length < 32) return null;
  return people_().find((p) => p.key === key) || null;
}

/** The owner, made on first setup. An older single-person link (the KEY property) keeps working as theirs. */
function ownerPerson_() {
  const found = people_().find((p) => p.owner);
  if (found) return found;
  const legacy = PropertiesService.getScriptProperties().getProperty("KEY");
  const owner = { id: Utilities.getUuid(), name: "Me", key: legacy || newKey_(), owner: true };
  sheet_("People").appendRow([owner.id, owner.name, owner.key, "yes", new Date(), ""]);
  return owner;
}

/**
 * A person's link: the installable app, told where this script is and whose key it is. (The page served by this
 * script itself, at the script's own address, still works too.) APP_URL in the script properties can point elsewhere.
 */
function linkFor_(person) {
  const props = PropertiesService.getScriptProperties();
  const app = props.getProperty("APP_URL") || "https://mr-fluff.github.io/fitness-app/";
  return `${app}?api=${encodeURIComponent(scriptUrl_())}&key=${person.key}`;
}

/**
 * The web app's real address (ending in /exec). Run from the editor, Google can give the test address (/dev) instead,
 * which only works for the script's editors; so a /exec address seen while serving the app is remembered, and EXEC_URL
 * in the script properties (the Web app URL from Deploy → Manage deployments) wins over both.
 */
function scriptUrl_() {
  const props = PropertiesService.getScriptProperties();
  const set = props.getProperty("EXEC_URL");
  if (set) return set.trim();
  const now = ScriptApp.getService().getUrl() || "";
  if (/\/exec$/.test(now)) {
    props.setProperty("SEEN_EXEC_URL", now);
    return now;
  }
  return props.getProperty("SEEN_EXEC_URL") || now;
}

/** Changes whenever the exercise list does, so the page only downloads it again when it has to. */
function libVersion_(bump) {
  const props = PropertiesService.getScriptProperties();
  let v = props.getProperty("LIB");
  if (!v || bump) {
    v = String(Date.now());
    props.setProperty("LIB", v);
  }
  return v;
}

// ---------- the one entry point the page can call ----------

/** What this server can do, so the app only offers what it can save (set types, RPE, notes and supersets need 2). */
const API_VERSION = 2;

/** Every request carries the person's key; the work itself is in private (_) functions, given that person. */
const API_ = {
  getApp: getApp_,
  exerciseHistory: exerciseHistory_,
  startWorkout: startWorkout_,
  addToWorkout: addToWorkout_,
  removeFromWorkout: removeFromWorkout_,
  setNote: setNote_,
  setSupersets: setSupersets_,
  logSet: logSet_,
  logWeight: logWeight_,
  deleteWeight: deleteWeight_,
  deleteSet: deleteSet_,
  finishWorkout: finishWorkout_,
  discardWorkout: discardWorkout_,
  addExercise: addExercise_,
  savePlan: savePlan_,
  deletePlan: deletePlan_,
  people: listPeople_,
  addPerson: addPerson_,
  renamePerson: renamePerson_,
  removePerson: removePerson_,
  updateServer: (person) => { ownerOnly_(person); return updateScript_(); },
};

function api(key, name, args) {
  const person = personByKey_(key);
  if (!person) throw new Error("This link isn't valid any more.");
  if (!Object.prototype.hasOwnProperty.call(API_, name)) throw new Error("Unknown action.");
  return API_[name](person, ...(args || []));
}

// ---------- reading ----------

function sheet_(name) {
  const book = SpreadsheetApp.getActive();
  const s = book.getSheetByName(name);
  if (s) return s;
  const made = book.insertSheet(name);
  made.appendRow(TABS[name]);
  made.setFrozenRows(1);
  return made;
}

/** A tab's rows as objects keyed by header, each with its sheet row number in `_row`. */
function rows_(name, columns) {
  const s = sheet_(name);
  const last = s.getLastRow();
  if (last < 2) return [];
  const header = TABS[name].slice(0, columns || TABS[name].length);
  return s
    .getRange(2, 1, last - 1, header.length)
    .getValues()
    .map((v, i) => Object.assign({ _row: i + 2 }, ...header.map((h, j) => ({ [h]: v[j] }))));
}

const iso = (d) => (d instanceof Date ? d.toISOString() : d ? String(d) : "");
const n = (v) => (v === "" || v === null ? null : Number(v));
const toSet = (r) => ({ id: r.Id, workout: r.Workout, exercise: r.Exercise, n: Number(r.Set), weight: n(r["Weight (kg)"]), reps: n(r.Reps), seconds: n(r.Seconds), metres: n(r.Metres), type: String(r.Type || ""), rpe: n(r.RPE) });
const mine_ = (person) => (r) => r.Person === person.id;

/** The list the page searches: the library and this person's own, without the long instructions (those come per exercise). */
function exerciseList_(person) {
  return rows_("Exercises", 8)
    .filter((r) => r.Name && (!r.Yours || r.Yours === person.id))
    .map((r) => ({ name: String(r.Name), muscles: String(r.Muscles), also: String(r["Also works"]), equipment: String(r.Equipment), kind: String(r.Kind), measure: String(r["Logged as"]) || "reps", yours: !!r.Yours, level: String(r.Level || "") }));
}

/**
 * Name → [how it's logged, whose it is ("" for the library)], cached until the list changes, so saving a set doesn't
 * read every exercise. Kept in the script cache (well under its 100 KB per entry).
 */
function exerciseIndex_() {
  const cache = CacheService.getScriptCache();
  const key = `index:${libVersion_()}`;
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const index = {};
  for (const r of rows_("Exercises", 7)) if (r.Name) index[String(r.Name)] = [String(r["Logged as"]) || "reps", r.Yours ? String(r.Yours) : ""];
  try { cache.put(key, JSON.stringify(index), 21600); } catch (e) {}
  return index;
}

/** How an exercise this person can use is logged, or null if it isn't one of theirs or the library's. */
function measureFor_(person, name) {
  const found = exerciseIndex_()[name];
  if (!found || (found[1] && found[1] !== person.id && found[1] !== "yes" && found[1] !== "true")) return null;
  return found[0];
}

/** Everything about one exercise: what it works, how to do it, its photos. */
function exerciseInfo_(name) {
  const r = rows_("Exercises").find((x) => x.Name === name);
  if (!r) return null;
  return {
    level: String(r.Level || ""),
    force: String(r.Force || ""),
    mechanic: String(r.Mechanic || ""),
    instructions: String(r.Instructions || "").split("\n").filter(Boolean),
    images: String(r.Images || "").split("\n").filter(Boolean),
  };
}

function planList_(person) {
  const plans = {};
  for (const r of rows_("Plans").filter(mine_(person))) {
    if (!r.Plan) continue;
    (plans[r.Plan] = plans[r.Plan] || []).push({ exercise: String(r.Exercise), order: Number(r.Order), sets: Number(r.Sets) || 3, target: String(r.Target), rest: r["Rest (s)"] === "" ? 90 : Number(r["Rest (s)"]), superset: String(r.Superset || "") });
  }
  return Object.keys(plans)
    .sort()
    .map((name) => ({ name, items: plans[name].sort((a, b) => a.order - b.order) }));
}

/** Everything the page shows, in one call. The exercise list only when the page's copy is out of date. */
function getApp_(person, haveLibrary) {
  ensureHeaders_();
  const workouts = rows_("Workouts").filter(mine_(person));
  const sets = rows_("Sets").filter(mine_(person)).map(toSet);
  // Sets grouped by workout once, rather than searched again for every workout (that slowed down as history grew).
  const byWorkout = {};
  for (const s of sets) (byWorkout[s.workout] = byWorkout[s.workout] || []).push(s);
  const finished = workouts.filter((w) => w.Finished).sort((a, b) => iso(b.Finished).localeCompare(iso(a.Finished)));
  const openRow = workouts.find((w) => !w.Finished);
  let open = null;
  if (openRow) {
    const names = String(openRow.Exercises).split("|").filter(Boolean);
    const rests = String(openRow["Rests (s)"]).split("|");
    const groups = String(openRow.Supersets || "").split("|");
    const mineNow = byWorkout[openRow.Id] || [];
    open = {
      id: openRow.Id,
      name: openRow.Name,
      started: iso(openRow.Started),
      note: String(openRow.Note || ""),
      items: names.map((exercise, i) => ({
        exercise,
        rest: Number(rests[i]) || 90,
        superset: groups[i] || "",
        sets: mineNow.filter((s) => s.exercise === exercise).sort((a, b) => a.n - b.n),
      })),
    };
  }
  // Last time's sets for every exercise this person has done, so the page can show them for any workout at once.
  const lastTimes = {};
  for (const w of finished) {
    for (const s of byWorkout[w.Id] || []) {
      if (lastTimes[s.exercise] && lastTimes[s.exercise].workout !== w.Id) continue;
      (lastTimes[s.exercise] = lastTimes[s.exercise] || { workout: w.Id, sets: [] }).sets.push(s);
    }
  }
  for (const k of Object.keys(lastTimes)) lastTimes[k] = lastTimes[k].sets.sort((a, b) => a.n - b.n);
  const lib = `${libVersion_()}:${person.id}`;
  return {
    api: API_VERSION,
    server: serverVersion_(),
    me: { name: person.name, owner: person.owner },
    libVersion: lib,
    exercises: haveLibrary === lib ? null : exerciseList_(person),
    plans: planList_(person),
    open,
    lastTimes,
    history: finished.map((w) => summary_(w, byWorkout[w.Id] || [])),
    weights: rows_("Body")
      .filter(mine_(person))
      .map((r) => ({ id: r.Id, day: r.Date instanceof Date ? Utilities.formatDate(r.Date, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(r.Date).slice(0, 10), kg: Number(r["Weight (kg)"]) }))
      .sort((a, b) => a.day.localeCompare(b.day)),
  };
}

/** After an update adds columns, their headers go on each tab (once, so a normal read costs one property lookup). */
function ensureHeaders_() {
  const props = PropertiesService.getScriptProperties();
  const want = Object.values(TABS).map((h) => h.length).join(",");
  if (props.getProperty("HEADERS") === want) return;
  for (const [name, header] of Object.entries(TABS)) sheet_(name).getRange(1, 1, 1, header.length).setValues([header]);
  props.setProperty("HEADERS", want);
}

/** One finished workout. mine: its sets. Warm-ups don't count towards volume. */
function summary_(w, mine) {
  const minutes = Math.max(0, Math.round((new Date(w.Finished) - new Date(w.Started)) / 60000));
  const work = mine.filter((s) => s.type !== "warmup");
  return { id: w.Id, name: w.Name, started: iso(w.Started), finished: iso(w.Finished), minutes, sets: work.length, volume: Math.round(work.reduce((t, s) => t + (s.weight || 0) * (s.reps || 0), 0)), detail: mine, note: String(w.Note || "") };
}

/** One exercise for this person: what it is (info) and their history with it, newest first, and their best set. */
function exerciseHistory_(person, name) {
  const ex = exerciseList_(person).find((e) => e.name === name);
  const measure = ex ? ex.measure : "reps";
  const workouts = rows_("Workouts").filter(mine_(person)).filter((w) => w.Finished);
  const sets = rows_("Sets").filter(mine_(person)).map(toSet).filter((s) => s.exercise === name);
  const sessions = workouts
    .map((w) => ({ when: iso(w.Finished), name: w.Name, sets: sets.filter((s) => s.workout === w.Id).sort((a, b) => a.n - b.n) }))
    .filter((s) => s.sets.length)
    .sort((a, b) => b.when.localeCompare(a.when))
    .map((s) => Object.assign(s, { best: Math.max(...s.sets.map((x) => setScore(measure, x))) }));
  let best = null;
  for (const s of sessions) for (const x of s.sets) if (!best || setScore(measure, x) > best.score) best = { set: x, score: setScore(measure, x) };
  return { measure, sessions, best, info: exerciseInfo_(name) };
}

// ---------- writing (each under the lock, each only touching this person's rows) ----------

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

/** Starts a workout from one of this person's plans, or empty. With one already open, that one comes back instead. */
function startWorkout_(person, planName) {
  return locked_(() => {
    const open = rows_("Workouts").filter(mine_(person)).find((w) => !w.Finished);
    if (open) return open.Id;
    const plan = planName ? planList_(person).find((p) => p.name === planName) : null;
    const id = Utilities.getUuid();
    sheet_("Workouts").appendRow([id, plan ? plan.name : "Workout", new Date(), "", plan ? plan.items.map((i) => i.exercise).join("|") : "", plan ? plan.items.map((i) => i.rest).join("|") : "", person.id, "", plan ? plan.items.map((i) => i.superset || "").join("|") : ""]);
    return id;
  });
}

function openRowOf_(person, workoutId) {
  const w = rows_("Workouts").find((r) => r.Id === workoutId && r.Person === person.id && !r.Finished);
  if (!w) throw new Error("That workout is finished or gone.");
  return w;
}

function setWorkoutExercises_(w, names, rests, groups) {
  const col = TABS.Workouts.indexOf("Exercises") + 1;
  sheet_("Workouts").getRange(w._row, col, 1, 2).setValues([[names.join("|"), rests.join("|")]]);
  if (groups) sheet_("Workouts").getRange(w._row, TABS.Workouts.indexOf("Supersets") + 1).setValue(groups.join("|"));
}

function addToWorkout_(person, workoutId, exercise) {
  return locked_(() => {
    const w = openRowOf_(person, workoutId);
    const names = String(w.Exercises).split("|").filter(Boolean);
    if (names.includes(exercise)) return;
    if (!measureFor_(person, exercise)) throw new Error("Choose an exercise from the list.");
    const rests = String(w["Rests (s)"]).split("|").filter((r) => r !== "");
    const groups = String(w.Supersets || "").split("|");
    setWorkoutExercises_(w, [...names, exercise], [...rests, 90], [...names.map((_, i) => groups[i] || ""), ""]);
  });
}

function removeFromWorkout_(person, workoutId, exercise) {
  return locked_(() => {
    const w = openRowOf_(person, workoutId);
    const names = String(w.Exercises).split("|").filter(Boolean);
    const rests = String(w["Rests (s)"]).split("|");
    const groups = names.map((_, i) => String(w.Supersets || "").split("|")[i] || "");
    const at = names.indexOf(exercise);
    if (at < 0) return;
    names.splice(at, 1);
    rests.splice(at, 1);
    groups.splice(at, 1);
    setWorkoutExercises_(w, names, rests.filter((r) => r !== ""), groups);
    for (const s of rows_("Sets").filter((r) => r.Workout === workoutId && r.Exercise === exercise).reverse()) sheet_("Sets").deleteRow(s._row);
  });
}

/**
 * Logs a set. The page sends its number (it knows the sets so far), so this doesn't read every set ever logged, and
 * its own id for the set (client): if the same set arrives twice (a retry after the answer got lost), the first one's
 * id comes back instead of a second row.
 */
function logSet_(person, workoutId, exercise, input, number, client) {
  return locked_(() => {
    if (client) {
      // Only the one column is read, so this stays quick however many sets there are.
      const sheet = sheet_("Sets");
      const last = sheet.getLastRow();
      if (last >= 2) {
        const col = TABS.Sets.indexOf("Client") + 1;
        const at = sheet.getRange(2, col, last - 1, 1).getValues().findIndex(([v]) => v === client);
        if (at >= 0) return sheet.getRange(at + 2, 1).getValue();
      }
    }
    openRowOf_(person, workoutId);
    const set = cleanSet(measureFor_(person, exercise) || "reps", input);
    const extra = cleanExtras(input);
    const n = Number.isInteger(number) && number > 0 ? number : rows_("Sets").filter((s) => s.Workout === workoutId && s.Exercise === exercise).length + 1;
    const id = Utilities.getUuid();
    sheet_("Sets").appendRow([id, workoutId, exercise, n, set.weight ?? "", set.reps ?? "", set.seconds ?? "", set.metres ?? "", new Date(), person.id, extra.type, extra.rpe ?? "", client ? String(client).slice(0, 40) : ""]);
    return id;
  });
}

/** A note on the open workout (how it felt, what to change next time). */
function setNote_(person, workoutId, note) {
  return locked_(() => {
    const w = openRowOf_(person, workoutId);
    sheet_("Workouts").getRange(w._row, TABS.Workouts.indexOf("Note") + 1).setValue(String(note || "").slice(0, 2000));
  });
}

/** Which exercises of the open workout are done back to back: one group label per exercise ("" for none). */
function setSupersets_(person, workoutId, groups) {
  return locked_(() => {
    const w = openRowOf_(person, workoutId);
    const names = String(w.Exercises).split("|").filter(Boolean);
    const clean = names.map((_, i) => String((groups || [])[i] || "").replace(/[^A-Za-z0-9]/g, "").slice(0, 4));
    sheet_("Workouts").getRange(w._row, TABS.Workouts.indexOf("Supersets") + 1).setValue(clean.join("|"));
  });
}

/** Logs this person's body weight for a day (today unless given). One entry per day: a second replaces the first. */
function logWeight_(person, kg, dayIso) {
  return locked_(() => {
    const weight = cleanWeight(kg);
    const day = dayIso ? String(dayIso).slice(0, 10) : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const same = rows_("Body").find((r) => r.Person === person.id && iso(r.Date).slice(0, 10) === day);
    if (same) {
      sheet_("Body").getRange(same._row, TABS.Body.indexOf("Weight (kg)") + 1).setValue(weight);
      return same.Id;
    }
    const id = Utilities.getUuid();
    sheet_("Body").appendRow([id, person.id, day, weight]);
    return id;
  });
}

function deleteWeight_(person, id) {
  return locked_(() => {
    const r = rows_("Body").find((x) => x.Id === id && x.Person === person.id);
    if (r) sheet_("Body").deleteRow(r._row);
  });
}

function deleteSet_(person, setId) {
  return locked_(() => {
    const s = rows_("Sets").find((r) => r.Id === setId && r.Person === person.id);
    if (s) sheet_("Sets").deleteRow(s._row);
  });
}

function finishWorkout_(person, workoutId) {
  return locked_(() => {
    const w = openRowOf_(person, workoutId);
    sheet_("Workouts").getRange(w._row, TABS.Workouts.indexOf("Finished") + 1).setValue(new Date());
  });
}

function discardWorkout_(person, workoutId) {
  return locked_(() => {
    for (const s of rows_("Sets").filter((r) => r.Workout === workoutId && r.Person === person.id).reverse()) sheet_("Sets").deleteRow(s._row);
    const w = rows_("Workouts").find((r) => r.Id === workoutId && r.Person === person.id);
    if (w) sheet_("Workouts").deleteRow(w._row);
  });
}

/** Adds one of this person's own exercises; a name already in their list (ignoring case) is refused. */
function addExercise_(person, input) {
  return locked_(() => {
    const name = String(input.name || "").replace(/\s+/g, " ").trim();
    if (!name) throw new Error("Give the exercise a name.");
    if (exerciseList_(person).some((e) => fold(e.name) === fold(name))) throw new Error(`“${name}” is already in the list.`);
    if (!["reps", "time", "distance"].includes(input.measure)) throw new Error("Choose how it's logged.");
    sheet_("Exercises").appendRow([name, String(input.muscles || "").toLowerCase(), "", String(input.equipment || "").toLowerCase(), input.kind || "strength", input.measure, person.id]);
    libVersion_(true);
  });
}

/** Saves one of this person's plans: its exercises in order, with sets, target and rest. Renaming replaces the old name's rows. */
function savePlan_(person, oldName, name, items) {
  return locked_(() => {
    name = String(name || "").replace(/\s+/g, " ").trim();
    if (!name) throw new Error("Give the plan a name.");
    if (name !== oldName && planList_(person).some((p) => fold(p.name) === fold(name))) throw new Error(`You already have a plan called “${name}”.`);
    for (const r of rows_("Plans").filter(mine_(person)).filter((r) => r.Plan === oldName || r.Plan === name).reverse()) sheet_("Plans").deleteRow(r._row);
    const rowsToAdd = items.map((it, i) => [name, i + 1, it.exercise, Math.min(10, Math.max(1, Number(it.sets) || 3)), String(it.target || ""), Math.min(600, Math.max(0, Number(it.rest) || 0)), person.id, String(it.superset || "").replace(/[^A-Za-z0-9]/g, "").slice(0, 4)]);
    if (rowsToAdd.length) {
      const s = sheet_("Plans");
      s.getRange(s.getLastRow() + 1, 1, rowsToAdd.length, TABS.Plans.length).setValues(rowsToAdd);
    }
    return name;
  });
}

function deletePlan_(person, name) {
  return locked_(() => {
    for (const r of rows_("Plans").filter(mine_(person)).filter((r) => r.Plan === name).reverse()) sheet_("Plans").deleteRow(r._row);
  });
}

// ---------- people (the owner only) ----------

function ownerOnly_(person) {
  if (!person.owner) throw new Error("Only the app's owner can do that.");
}

function listPeople_(person) {
  ownerOnly_(person);
  return people_().map((p) => ({ id: p.id, name: p.name, owner: p.owner, link: linkFor_(p) }));
}

/** Adds a friend with their own private link. */
function addPerson_(person, name) {
  ownerOnly_(person);
  return locked_(() => {
    name = String(name || "").replace(/\s+/g, " ").trim();
    if (!name) throw new Error("Give them a name.");
    if (people_().some((p) => fold(p.name) === fold(name))) throw new Error(`There's already someone called “${name}”.`);
    const friend = { id: Utilities.getUuid(), name, key: newKey_(), owner: false };
    sheet_("People").appendRow([friend.id, friend.name, friend.key, "", new Date(), ""]);
    return { id: friend.id, name, link: linkFor_(friend) };
  });
}

function renamePerson_(person, id, name) {
  if (id !== person.id) ownerOnly_(person);
  return locked_(() => {
    name = String(name || "").replace(/\s+/g, " ").trim();
    if (!name) throw new Error("Give them a name.");
    const r = rows_("People").find((x) => x.Id === id && !x.Removed);
    if (r) sheet_("People").getRange(r._row, 2).setValue(name);
  });
}

/** Turns a friend's link off. Their workouts stay in the Sheet; the owner can't be removed. */
function removePerson_(person, id) {
  ownerOnly_(person);
  return locked_(() => {
    const r = rows_("People").find((x) => x.Id === id && !x.Removed);
    if (!r) return;
    if (r.Owner === true || r.Owner === "yes") throw new Error("You can't remove yourself.");
    sheet_("People").getRange(r._row, TABS.People.indexOf("Removed") + 1).setValue(new Date());
  });
}
