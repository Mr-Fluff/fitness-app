// Updates this script from GitHub, so a new version reaches your Sheet without pasting files into the editor.
//
// The installable app's repo (fitness-app, public) carries a copy of these files in server/, with version.json listing
// each file's SHA-256. Updating downloads them, checks them against that list, replaces this project's files through
// the Apps Script API (keeping this Sheet's time zone and any files of your own), makes a new version and points your
// web app's deployment at it, so the same link gets it. The owner starts it from the app (settings), or you can run
// updateFromGitHub here in the editor.
//
// Needs, once: the Apps Script API switched on for your account (script.google.com/home/usersettings), and this
// project's appsscript.json with the scopes below (it comes with the update after that).

const UPDATE_FROM = "https://raw.githubusercontent.com/Mr-Fluff/fitness-app/main/server/";
// [name in the project, type, file in server/]
const SERVER_FILES = [
  ["Code", "SERVER_JS", "Code.js"],
  ["Logic", "SERVER_JS", "Logic.js"],
  ["Library", "SERVER_JS", "Library.js"],
  ["Updater", "SERVER_JS", "Updater.js"],
  ["Index", "HTML", "Index.html"],
  ["appsscript", "JSON", "appsscript.json"],
];

/** Run this from the editor: the first time it asks for your OK, after that the app's Update button does the same. */
function updateFromGitHub() {
  const result = updateScript_();
  Logger.log(result.message);
  return result;
}

/** Points the live link back at the version before the last update (run from the editor if an update misbehaves). */
function rollBack() {
  const props = PropertiesService.getScriptProperties();
  const before = Number(props.getProperty("PREVIOUS_VERSION_NUMBER"));
  if (!before) return Logger.log("There's no earlier version to go back to.");
  for (const d of webAppDeployments_()) scriptApi_("put", `/deployments/${d.deploymentId}`, { deploymentConfig: { scriptId: ScriptApp.getScriptId(), versionNumber: before, manifestFileName: "appsscript", description: "Fitness, rolled back" } });
  props.deleteProperty("VERSION");
  Logger.log(`Your link is back on version ${before}.`);
}

/** The version of Fitness this script is running ("" before its first update from GitHub). */
function serverVersion_() {
  return PropertiesService.getScriptProperties().getProperty("VERSION") || "";
}

function updateScript_() {
  const props = PropertiesService.getScriptProperties();
  const base = props.getProperty("UPDATE_FROM") || UPDATE_FROM;
  const download = (file) => {
    const res = UrlFetchApp.fetch(`${base}${file}?t=${Date.now()}`, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) throw new Error(`Couldn't download ${file} from GitHub (${res.getResponseCode()}). Try again in a minute.`);
    return res.getContentText("UTF-8");
  };
  const want = JSON.parse(download("version.json"));
  const files = SERVER_FILES.map(([name, type, file]) => {
    const source = download(file);
    if (!want.files || want.files[file] !== sha256_(source)) throw new Error("GitHub is still publishing the update. Try again in a few minutes.");
    return { name, type, source };
  });

  const current = scriptApi_("get", "/content").files || [];
  // This Sheet's own settings (its time zone) stay; the rest of the manifest comes with the update.
  const oldManifest = current.find((f) => f.name === "appsscript");
  const manifest = files.find((f) => f.name === "appsscript");
  if (oldManifest) {
    const merged = JSON.parse(manifest.source);
    merged.timeZone = JSON.parse(oldManifest.source).timeZone || merged.timeZone;
    manifest.source = JSON.stringify(merged, null, 2);
  }
  // Files you added yourself stay too (the API replaces every file, so they're sent back as they are).
  const ours = new Set(files.map((f) => f.name));
  const yours = current.filter((f) => !ours.has(f.name)).map((f) => ({ name: f.name, type: f.type, source: f.source }));
  scriptApi_("put", "/content", { files: [...files, ...yours] });

  const deployments = webAppDeployments_();
  if (!deployments.length) throw new Error("This script has no web app deployment to update. Deploy it once as a web app (Deploy, New deployment).");
  const version = scriptApi_("post", "/versions", { description: `Fitness ${want.version}` });
  const before = deployments[0].deploymentConfig.versionNumber;
  for (const d of deployments) {
    scriptApi_("put", `/deployments/${d.deploymentId}`, { deploymentConfig: { scriptId: ScriptApp.getScriptId(), versionNumber: version.versionNumber, manifestFileName: "appsscript", description: `Fitness ${want.version}` } });
  }
  props.setProperty("PREVIOUS_VERSION_NUMBER", String(before));
  props.setProperty("VERSION", want.version);
  return { version: want.version, message: `Updated to Fitness ${want.version} (script version ${version.versionNumber}). Your link stays the same.` };
}

/** The web app deployment(s) behind your link: the one in EXEC_URL if it's set, otherwise every versioned web app. */
function webAppDeployments_() {
  const all = (scriptApi_("get", "/deployments").deployments || []).filter(
    (d) => d.deploymentConfig && d.deploymentConfig.versionNumber && (d.entryPoints || []).some((e) => e.entryPointType === "WEB_APP"),
  );
  const props = PropertiesService.getScriptProperties();
  const exec = props.getProperty("EXEC_URL") || props.getProperty("SEEN_EXEC_URL") || "";
  const mine = all.filter((d) => exec.includes(`/s/${d.deploymentId}/`));
  return mine.length ? mine : all;
}

/** A call to the Apps Script API on this project, as you. Errors come back in words that say what to do. */
function scriptApi_(method, path, body) {
  const res = UrlFetchApp.fetch(`https://script.googleapis.com/v1/projects/${ScriptApp.getScriptId()}${path}`, {
    method,
    contentType: "application/json",
    payload: body ? JSON.stringify(body) : undefined,
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
    muteHttpExceptions: true,
  });
  const code = res.getResponseCode();
  const text = res.getContentText();
  if (code < 300) return text ? JSON.parse(text) : {};
  let message = text;
  try { message = JSON.parse(text).error.message; } catch (e) {}
  if (/not enabled the Apps Script API|User has not enabled/i.test(message)) {
    throw new Error("Switch on the Apps Script API once: open script.google.com/home/usersettings, turn on Google Apps Script API, then try again.");
  }
  if (/insufficient|scope/i.test(message)) {
    throw new Error("Updates need your OK once: open this Sheet's Apps Script, run updateFromGitHub and allow it.");
  }
  throw new Error(`Google said: ${message}`);
}

function sha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map((b) => (b < 0 ? b + 256 : b).toString(16).padStart(2, "0"))
    .join("");
}
