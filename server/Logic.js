// Pure rules with no Google services in them, so Node can test them (test/logic.test.js) and Apps Script can run them.
// In Apps Script every file shares one global scope; under Node the bottom of this file exports them.

/** Checks a set for how its exercise is logged, and keeps only what it needs. Throws a readable error otherwise. */
function cleanSet(measure, input) {
  const num = (v) => (v === "" || v === null || v === undefined ? null : Number(v));
  const whole = (n, min, max) => Number.isInteger(n) && n >= min && n <= max;
  if (measure === "reps") {
    const weight = num(input.weight);
    const reps = num(input.reps);
    if (weight !== null && (!Number.isFinite(weight) || weight < 0 || weight > 1000 || Math.round(weight * 4) !== weight * 4)) {
      throw new Error("Weight is from 0 to 1000 kg, in steps of 0.25 (leave it empty for bodyweight).");
    }
    if (!whole(reps, 1, 1000)) throw new Error("Reps are a whole number from 1 to 1000.");
    return { weight, reps, seconds: null, metres: null };
  }
  if (measure === "time") {
    const seconds = num(input.seconds);
    if (!whole(seconds, 1, 86400)) throw new Error("Time is a whole number of seconds.");
    return { weight: null, reps: null, seconds, metres: null };
  }
  const metres = num(input.metres);
  if (!whole(metres, 1, 100000)) throw new Error("Distance is a whole number of metres.");
  return { weight: null, reps: null, seconds: null, metres };
}

/** A body weight in kg: 20 to 400, to one decimal place. */
function cleanWeight(value) {
  const kg = Number(String(value ?? "").replace(",", "."));
  if (String(value ?? "").trim() === "" || !Number.isFinite(kg) || kg < 20 || kg > 400) throw new Error("Weight is from 20 to 400 kg.");
  return Math.round(kg * 10) / 10;
}

/** How good a set is: Epley's one-rep max for weight and reps (one rep is the weight), else reps, seconds or metres. */
function setScore(measure, s) {
  if (measure === "time") return s.seconds || 0;
  if (measure === "distance") return s.metres || 0;
  if (s.weight === null || s.weight === undefined || s.weight === "") return s.reps || 0;
  if ((s.reps || 0) <= 1) return Number(s.weight);
  return Math.round(Number(s.weight) * (1 + s.reps / 30) * 10) / 10;
}

/** What the next set starts filled in with: the set before it today, else the same set last time, else last time's last. */
function prefill(today, lastTime) {
  return today[today.length - 1] || lastTime[today.length] || lastTime[lastTime.length - 1] || null;
}

/** "60 kg × 8", "Bodyweight × 12", "1:30", "400 m". */
function setText(s) {
  if (s.reps !== null && s.reps !== undefined && s.reps !== "") return `${s.weight === null || s.weight === "" || s.weight === undefined ? "Bodyweight" : `${s.weight} kg`} × ${s.reps}`;
  if (s.seconds) return `${Math.floor(s.seconds / 60)}:${String(s.seconds % 60).padStart(2, "0")}`;
  return `${s.metres} m`;
}

/** A set's type and effort, kept only if they make sense: type is "", warmup, drop or failure; RPE 6 to 10 in halves. */
function cleanExtras(input) {
  const type = ["warmup", "drop", "failure"].includes(input && input.type) ? input.type : "";
  const raw = input && input.rpe !== undefined && input.rpe !== null && input.rpe !== "" ? Number(input.rpe) : null;
  const rpe = raw !== null && Number.isFinite(raw) && raw >= 6 && raw <= 10 && Math.round(raw * 2) === raw * 2 ? raw : null;
  return { type, rpe };
}

/**
 * The plates for each side of the bar, heaviest first, from what most gyms have. leftover is what couldn't be made
 * (when the total isn't reachable in those steps).
 */
function platesFor(total, bar, available) {
  const plates = available || [25, 20, 15, 10, 5, 2.5, 1.25];
  let side = Math.round(((Number(total) - Number(bar)) / 2) * 100) / 100;
  if (!(side > 0)) return { perSide: [], leftover: 0 };
  const perSide = [];
  for (const p of plates) {
    while (side >= p - 1e-9) {
      perSide.push(p);
      side = Math.round((side - p) * 100) / 100;
    }
  }
  return { perSide, leftover: Math.round(side * 2 * 100) / 100 };
}

/** Warm-up sets building to a working weight: the bar, then about 40, 60 and 80 percent, rounded to 2.5 kg. */
function warmupsFor(work, bar) {
  const w = Number(work);
  const b = Number(bar) || 20;
  if (!(w > b)) return [];
  const round = (x) => Math.max(b, Math.round(x / 2.5) * 2.5);
  const steps = [[b, 10], [round(w * 0.4), 5], [round(w * 0.6), 3], [round(w * 0.8), 2]];
  const out = [];
  for (const [weight, reps] of steps) if (weight < w && !out.some((s) => s.weight === weight)) out.push({ weight, reps });
  return out;
}

/**
 * The weight to try today: last time's working weight plus a step (2.5 kg, or 1 kg under 20 kg) when every working set
 * reached the top of the target range ("8-12" → 12, "8" → 8). Otherwise null: stay where you were.
 */
function nextWeight(lastSets, target) {
  const top = Number(String(target || "").split("-").pop());
  const work = (lastSets || []).filter((s) => s.type !== "warmup" && s.weight !== null && s.weight !== undefined && s.weight !== "");
  if (!work.length || !Number.isFinite(top) || top <= 0) return null;
  if (!work.every((s) => Number(s.reps) >= top)) return null;
  const heaviest = Math.max(...work.map((s) => Number(s.weight)));
  return heaviest + (heaviest < 20 ? 1 : 2.5);
}

/**
 * Weeks in a row that you trained at least `goal` times, counting back from this week (Monday to Sunday). This week
 * counts once it's reached; until then the run carries on from last week, so a week in progress never breaks it.
 */
function weeksOnGoal(finished, goal, now) {
  const today = now ? new Date(now) : new Date();
  const monday = new Date(today.getFullYear(), today.getMonth(), today.getDate() - ((today.getDay() + 6) % 7));
  const counts = {};
  for (const d of finished || []) {
    const back = Math.ceil((monday.getTime() - new Date(d).getTime()) / (7 * 86400000));
    const k = new Date(d) >= monday ? 0 : Math.max(1, back);
    counts[k] = (counts[k] || 0) + 1;
  }
  let run = (counts[0] || 0) >= goal ? 1 : 0;
  for (let k = 1; (counts[k] || 0) >= goal; k++) run++;
  return run;
}

/** Lower case, apostrophes and hyphens folded: "farmers carry" finds Farmer's carry, "pull up" finds Pull-up. */
function fold(text) {
  return String(text).toLowerCase().replace(/['’]/g, "").replace(/[-–/]+/g, " ").replace(/\s+/g, " ").trim();
}

/** free-exercise-db (public domain, the Unlicense), pinned to one commit so every setup gets the same list. */
const EXERCISE_DB = "https://raw.githubusercontent.com/yuhonas/free-exercise-db/f00c92c7dcf1216a928a52c3706c7ce8e2f71ed5";

/**
 * Two names for one exercise: case, spaces, hyphens, apostrophes and a plural "s" don't count ("Pull-up" and
 * "Pullups", "Hammer curl" and "Hammer Curls"). Brackets do, so "Front Squat (Clean Grip)" stays its own variant.
 */
function sameKey(name) {
  return fold(name)
    .replace(/[^a-z0-9() ]/g, " ")
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => w.replace(/(?<=[a-z]{3})s$/, ""))
    .join("");
}

/** Ours that the database has under another name: ours goes, the database's (with photos and how-to) stays. */
const SAME_AS = {
  "Barbell bench press": "Barbell Bench Press - Medium Grip",
  "Decline bench press": "Decline Barbell Bench Press",
  "Guillotine press": "Barbell Guillotine Bench Press",
  "Close-grip bench press": "Close-Grip Barbell Bench Press",
  "Barbell row": "Bent Over Barbell Row",
  "Deadlift": "Barbell Deadlift",
  "Back squat": "Barbell Squat",
  "Front squat": "Front Barbell Squat",
  "Back extension": "Hyperextensions (Back Extensions)",
  "Hip thrust": "Barbell Hip Thrust",
  "Arnold press": "Arnold Dumbbell Press",
  "Bradford press": "Standing Bradford Press",
  "Lateral raise": "Side Lateral Raise",
  "Upright row": "Upright Barbell Row",
  "Dumbbell curl": "Dumbbell Bicep Curl",
  "Reverse curl": "Reverse Barbell Curl",
  "Overhead cable extension": "Cable Rope Overhead Triceps Extension",
  "Leg curl": "Lying Leg Curls",
  "Overhead press": "Standing Military Press",
};

/**
 * The Exercises tab's built-in rows: every exercise in free-exercise-db (about 870, with muscles, equipment, level,
 * force, mechanic, step-by-step instructions and photos), then ours that it doesn't have, sorted by name, with no
 * two the same (sameKey, SAME_AS). `renames` maps each of our names that was dropped to the one kept, so plans and
 * history that used it can follow.
 * Row: [name, main muscles, also works, equipment, kind, logged as, level, force, mechanic, instructions, images].
 */
function buildLibrary(db, ours) {
  const muscle = (m) => ({ abdominals: "abs", quadriceps: "quads" })[m] || m;
  const equipment = (e) => ({ "body only": "bodyweight", kettlebells: "kettlebell", "e-z curl bar": "ez bar", bands: "band" })[e] || e || "none";
  const measure = (x) => {
    const name = fold(x.name);
    if (/\b(walk|carry|yoke|sled|drag|sprint|run)\b/.test(name) && x.category !== "stretching") return "distance";
    if (x.category === "stretching" || x.category === "cardio" || /\b(plank|hold|wall sit|hang)\b/.test(name)) return "time";
    return "reps";
  };
  const rows = [];
  const kept = new Map(); // sameKey → the name kept
  for (const x of db) {
    if (kept.has(sameKey(x.name))) continue;
    kept.set(sameKey(x.name), x.name);
    rows.push([
      x.name,
      (x.primaryMuscles || []).map(muscle).join(", "),
      (x.secondaryMuscles || []).map(muscle).join(", "),
      equipment(x.equipment),
      x.category || "",
      measure(x),
      x.level || "",
      x.force || "",
      x.mechanic || "",
      (x.instructions || []).join("\n"),
      (x.images || []).map((i) => `${EXERCISE_DB}/exercises/${i}`).join("\n"),
    ]);
  }
  const renames = {};
  for (const [name, muscles, also, equip, kind, how] of ours) {
    const alias = SAME_AS[name] && kept.get(sameKey(SAME_AS[name]));
    const same = alias || kept.get(sameKey(name));
    if (same) {
      if (same !== name) renames[name] = same;
      continue;
    }
    kept.set(sameKey(name), name);
    rows.push([name, muscles, also, equip, kind, how, "", "", "", "", ""]);
  }
  return { rows: rows.sort((a, b) => a[0].localeCompare(b[0])), renames };
}

if (typeof module !== "undefined") module.exports = { cleanSet, cleanExtras, platesFor, warmupsFor, nextWeight, weeksOnGoal, cleanWeight, setScore, prefill, setText, fold, sameKey, buildLibrary, EXERCISE_DB };
