// Allmach Teams capability probe. Plain browser JavaScript, TeamsJS v2 (window.microsoftTeams).
// Privacy: nothing is sent anywhere. The report contains capability results and host info only:
// no names, e-mail addresses, user/tenant/meeting/chat ids, and no audio.
'use strict';

const PROBE_VERSION = '1.0.0';
const T = window.microsoftTeams;
const report = {
  probe: PROBE_VERSION,
  teamsJs: T ? T.version : null,
  at: new Date().toISOString(),
  userAgent: navigator.userAgent,
  context: {},
  capabilities: {},
  meeting: {},
  tests: {},
};
let inTeams = false;

const $ = (id) => document.getElementById(id);

function log(msg) {
  const li = document.createElement('li');
  li.textContent = `${new Date().toLocaleTimeString()}  ${msg}`;
  $('log').appendChild(li);
}

function row(table, name, value, status) {
  const tr = document.createElement('tr');
  const th = document.createElement('th');
  th.textContent = name;
  const td = document.createElement('td');
  td.textContent = value === undefined || value === null ? '-' : String(value);
  if (status) td.className = status;
  tr.append(th, td);
  table.appendChild(tr);
}

function result(id, status, detail) {
  report.tests[id] = { status, detail };
  log(`${id}: ${status}${detail ? ` - ${detail}` : ''}`);
}

function errText(e) {
  if (!e) return 'unknown error';
  const parts = [e.name, e.errorCode, e.message].filter((v) => v !== undefined && v !== null && v !== '');
  return parts.length ? parts.join(' ') : String(e);
}

function withTimeout(promise, ms, label) {
  return Promise.race([
    promise,
    new Promise((_, reject) => setTimeout(() => reject(new Error(`${label}: no answer in ${ms} ms`)), ms)),
  ]);
}

// ---------- 1. Context ----------
async function probeContext() {
  const table = $('context-table');
  table.replaceChildren();
  if (!T) {
    row(table, 'TeamsJS', 'failed to load', 'no');
    return;
  }
  try {
    await withTimeout(T.app.initialize(), 6000, 'app.initialize');
    inTeams = true;
  } catch (e) {
    row(table, 'Inside Teams?', `no (${errText(e)}). Open this page from the Teams app.`, 'no');
    report.context.inTeams = false;
    return;
  }

  const ctx = await T.app.getContext();
  const host = (ctx.app && ctx.app.host) || {};
  const c = {
    inTeams: true,
    hostName: host.name,
    clientType: host.clientType,
    ringId: host.ringId,
    frameContext: ctx.page && ctx.page.frameContext,
    pageId: ctx.page && ctx.page.id,
    locale: ctx.app && ctx.app.locale,
    theme: ctx.app && ctx.app.theme,
    licenseType: ctx.user && ctx.user.licenseType,
    userType: ctx.user && ctx.user.userType,
    inMeetingOrCall: Boolean(ctx.meeting && ctx.meeting.id),
    inChat: Boolean(ctx.chat && ctx.chat.id),
    inChannel: Boolean(ctx.channel && ctx.channel.id),
  };
  report.context = c;
  const labels = {
    hostName: 'Host', clientType: 'Client (desktop/web/android/ios/macos)', ringId: 'Ring', frameContext: 'Frame context',
    pageId: 'Page (manifest entityId)', locale: 'Locale', theme: 'Theme', licenseType: 'Licence type', userType: 'User type',
    inMeetingOrCall: 'Inside a meeting or call?', inChat: 'Inside a chat?', inChannel: 'Inside a channel?',
  };
  Object.keys(labels).forEach((k) => row(table, labels[k], c[k], typeof c[k] === 'boolean' ? (c[k] ? 'yes' : '') : ''));
  T.app.notifySuccess && T.app.notifySuccess().catch(() => {});
}

// ---------- 2. Capabilities ----------
function probeCapabilities() {
  const table = $('caps-table');
  table.replaceChildren();
  if (!inTeams) {
    row(table, 'Skipped', 'not inside Teams', 'no');
    return;
  }
  const skip = new Set(['app', 'version', 'appInitialization', 'settings', 'tasks', 'menus', 'marketplace', 'monetization', 'mouseRelay', 'shortcutRelay']);
  const caps = {};
  const visit = (ns, path, depth) => {
    if (!ns || typeof ns !== 'object' || depth > 2) return;
    if (typeof ns.isSupported === 'function') {
      try {
        caps[path] = Boolean(ns.isSupported());
      } catch (e) {
        caps[path] = `error: ${errText(e)}`;
      }
    }
    Object.keys(ns).forEach((k) => {
      if (typeof ns[k] === 'object' && ns[k] !== null && !Array.isArray(ns[k]) && /^[a-z]/.test(k)) visit(ns[k], `${path}.${k}`, depth + 1);
    });
  };
  Object.keys(T).filter((k) => /^[a-z]/.test(k) && typeof T[k] === 'object' && !skip.has(k)).sort().forEach((k) => visit(T[k], k, 1));
  report.capabilities = caps;
  Object.keys(caps).sort().forEach((k) => row(table, k, caps[k] === true ? 'yes' : caps[k] === false ? 'no' : caps[k], caps[k] === true ? 'yes' : 'no'));
}

// ---------- 3. Meeting / call ----------
function cb(fn) {
  return new Promise((resolve) => {
    try {
      fn((err, value) => resolve({ err, value }));
    } catch (e) {
      resolve({ err: e, value: null });
    }
  });
}

async function probeMeeting() {
  const table = $('meeting-table');
  table.replaceChildren();
  if (!inTeams) {
    row(table, 'Skipped', 'not inside Teams', 'no');
    return;
  }
  const m = {};
  const r1 = await withTimeout(cb((done) => T.meeting.getIncomingClientAudioState(done)), 5000, 'audio state').catch((e) => ({ err: e }));
  m.incomingAudioState = r1.err ? `error: ${errText(r1.err)}` : (r1.value ? 'speaker ON for me' : 'speaker muted for me');
  row(table, 'Incoming audio state (getIncomingClientAudioState)', m.incomingAudioState, r1.err ? 'no' : 'yes');

  try {
    const d = await withTimeout(T.meeting.getMeetingDetailsVerbose(), 6000, 'meeting details');
    const details = (d && d.details) || {};
    m.meetingDetails = `ok: type=${details.type || '?'}${d.conversation ? ', has conversation' : ''}`;
    row(table, 'Meeting details (getMeetingDetailsVerbose)', m.meetingDetails, 'yes');
  } catch (e) {
    m.meetingDetails = `error: ${errText(e)}`;
    row(table, 'Meeting details (getMeetingDetailsVerbose)', m.meetingDetails, 'no');
  }

  const r3 = await withTimeout(cb((done) => T.meeting.getAppContentStageSharingCapabilities(done)), 5000, 'stage').catch((e) => ({ err: e }));
  m.stageSharing = r3.err ? `error: ${errText(r3.err)}` : JSON.stringify(r3.value);
  row(table, 'Share app to meeting stage', m.stageSharing, r3.err ? 'no' : 'yes');

  m.callApiSupported = T.call && T.call.isSupported ? T.call.isSupported() : false;
  row(table, 'call.startCall supported (start a new call)', m.callApiSupported ? 'yes' : 'no', m.callApiSupported ? 'yes' : 'no');
  m.callAudioToApp = 'not available: the only API that gives an app the call audio (meeting.requestAppAudioHandling) is marked "Limited to Microsoft-internal use" in TeamsJS 2.59/2.60';
  row(table, 'Call audio delivered to the app', m.callAudioToApp, 'no');
  report.meeting = m;
}

function listenSpeaking() {
  if (!inTeams) return result('speakingState', 'skipped', 'not inside Teams');
  let events = 0;
  let detected = 0;
  try {
    T.meeting.registerSpeakingStateChangeHandler((s) => {
      events++;
      if (s && s.error) log(`speaking handler error: ${errText(s.error)}`);
      else if (s && s.isSpeakingDetected) detected++;
      log(`speaking state: ${s && s.isSpeakingDetected ? 'someone is speaking' : 'silence'}`);
    });
    log('Listening for speaking state for 20 s. Talk, and have the other person talk. (Needs the RSC permission OnlineMeetingIncomingAudio.Detect.Chat, which this probe does not request, so an error here is expected.)');
    setTimeout(() => result('speakingState', events ? 'works' : 'no events', `${events} events, ${detected} "speaking" (the app gets only yes/no, never audio or text)`), 20000);
  } catch (e) {
    result('speakingState', 'error', errText(e));
  }
}

// ---------- 4. Device tests ----------
async function testMic() {
  try {
    const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
    const tracks = stream.getAudioTracks();
    const label = tracks[0] ? (tracks[0].label ? 'a microphone' : 'unnamed device') : 'none';
    const ac = new (window.AudioContext || window.webkitAudioContext)();
    const an = ac.createAnalyser();
    ac.createMediaStreamSource(stream).connect(an);
    const buf = new Float32Array(an.fftSize);
    let peak = 0;
    const until = Date.now() + 5000;
    await new Promise((resolve) => {
      const tick = () => {
        an.getFloatTimeDomainData(buf);
        let sum = 0;
        for (const v of buf) sum += v * v;
        const rms = Math.sqrt(sum / buf.length);
        peak = Math.max(peak, rms);
        $('mic-meter').value = Math.min(1, rms * 5);
        if (Date.now() < until) requestAnimationFrame(tick); else resolve();
      };
      tick();
    });
    stream.getTracks().forEach((t) => t.stop());
    ac.close();
    result('microphone', 'works', `granted (${label}), peak level ${peak.toFixed(3)}`);
  } catch (e) {
    result('microphone', 'blocked', errText(e));
  }
}

async function testDisplay() {
  if (!navigator.mediaDevices || !navigator.mediaDevices.getDisplayMedia) return result('displayCapture', 'not available', 'getDisplayMedia missing in this host');
  try {
    const stream = await navigator.mediaDevices.getDisplayMedia({ video: true, audio: true });
    const audio = stream.getAudioTracks().length;
    stream.getTracks().forEach((t) => t.stop());
    result('displayCapture', 'works', `screen granted, ${audio} system-audio track(s)`);
  } catch (e) {
    result('displayCapture', 'blocked', errText(e));
  }
}

async function testRecord() {
  if (!window.MediaRecorder) return result('mediaRecorder', 'not available', 'MediaRecorder missing');
  try {
    const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
    const rec = new MediaRecorder(stream);
    const chunks = [];
    rec.ondataavailable = (e) => chunks.push(e.data);
    const done = new Promise((resolve) => { rec.onstop = resolve; });
    rec.start();
    log('Recording 5 s from your microphone...');
    setTimeout(() => rec.stop(), 5000);
    await done;
    stream.getTracks().forEach((t) => t.stop());
    const blob = new Blob(chunks, { type: rec.mimeType });
    const audio = $('playback');
    audio.src = URL.createObjectURL(blob);
    audio.hidden = false;
    result('mediaRecorder', 'works', `${(blob.size / 1024).toFixed(1)} KB ${rec.mimeType} kept in this page only (press play)`);
  } catch (e) {
    result('mediaRecorder', 'blocked', errText(e));
  }
}

function testMobileAudio() {
  if (!inTeams) return result('teamsAudioRecorder', 'skipped', 'not inside Teams');
  try {
    T.media.selectMedia({ mediaType: T.media.MediaType.Audio, maxMediaCount: 1 }, (err, attachments) => {
      if (err) result('teamsAudioRecorder', 'not available', errText(err));
      else result('teamsAudioRecorder', 'works', `${(attachments || []).length} recording(s) returned (discarded)`);
    });
  } catch (e) {
    result('teamsAudioRecorder', 'not available', errText(e));
  }
}

function testBackground() {
  const start = Date.now();
  let ticks = 0;
  let hiddenTicks = 0;
  let hiddenAt = null;
  let hiddenMs = 0;
  const onVis = () => {
    if (document.hidden) hiddenAt = Date.now();
    else if (hiddenAt) { hiddenMs += Date.now() - hiddenAt; hiddenAt = null; }
    log(`page is now ${document.hidden ? 'hidden' : 'visible'}`);
  };
  document.addEventListener('visibilitychange', onVis);
  const timer = setInterval(() => {
    ticks++;
    if (document.hidden) hiddenTicks++;
  }, 1000);
  log('Background test running for 30 s: switch to another chat or app now.');
  setTimeout(() => {
    clearInterval(timer);
    document.removeEventListener('visibilitychange', onVis);
    if (hiddenAt) hiddenMs += Date.now() - hiddenAt;
    const elapsed = Math.round((Date.now() - start) / 1000);
    result('background', hiddenMs ? 'measured' : 'not left', `${ticks} of ~${elapsed} timer ticks ran; ${hiddenTicks} while hidden (${Math.round(hiddenMs / 1000)} s hidden). Few/no hidden ticks = the app is paused or unloaded when not on screen.`);
  }, 30000);
}

function testLocalApp() {
  let blurred = false;
  const onBlur = () => { blurred = true; };
  window.addEventListener('blur', onBlur);
  try {
    if (inTeams && T.app.openLink) {
      T.app.openLink('allmach-probe://test').then(
        () => log('openLink accepted the custom URL'),
        (e) => log(`openLink refused: ${errText(e)}`),
      );
    } else {
      window.location.href = 'allmach-probe://test';
    }
  } catch (e) {
    log(`custom URL threw: ${errText(e)}`);
  }
  setTimeout(() => {
    window.removeEventListener('blur', onBlur);
    result('customUrlLaunch', 'see note', `${blurred ? 'focus left the page (an OS prompt/app may have opened)' : 'nothing happened'}. Even when allowed, this can only OPEN an app installed for that URL scheme, with a prompt; it cannot run commands or read call audio.`);
  }, 4000);
}

async function testLna() {
  if (!inTeams || !T.localNetworkAccess || !T.localNetworkAccess.isSupported()) return result('localNetworkAccess', 'not supported', 'this host does not offer it');
  try {
    const has = await T.localNetworkAccess.hasPermission();
    const granted = has || await T.localNetworkAccess.requestPermission();
    result('localNetworkAccess', granted ? 'granted' : 'denied', `hasPermission=${has}`);
  } catch (e) {
    result('localNetworkAccess', 'error', errText(e));
  }
}

async function testNotify() {
  if (!('Notification' in window)) return result('notifications', 'not available', 'Notification API missing');
  try {
    const p = Notification.permission === 'default' ? await Notification.requestPermission() : Notification.permission;
    if (p === 'granted') new Notification('Teams probe', { body: 'Test notification' });
    result('notifications', p, '');
  } catch (e) {
    result('notifications', 'blocked', errText(e));
  }
}

// ---------- Report ----------
async function copyReport() {
  const text = JSON.stringify(report, null, 2);
  try {
    await navigator.clipboard.writeText(text);
    $('copy-status').textContent = 'Copied. Paste it into the chat with Claude.';
  } catch (e) {
    // Clipboard API is often blocked in embedded frames: show the text to copy by hand.
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.rows = 12;
    ta.style.width = '100%';
    $('copy-status').replaceChildren('Copy blocked here; select all in the box and copy:', ta);
    ta.select();
  }
}

async function runProbe() {
  report.tests = {};
  await probeContext();
  probeCapabilities();
  await probeMeeting();
  log('Automatic tests done. Try the buttons in section 4.');
}

function wire() {
  $('copy').onclick = copyReport;
  $('rerun').onclick = runProbe;
  $('speaking').onclick = listenSpeaking;
  $('t-mic').onclick = testMic;
  $('t-display').onclick = testDisplay;
  $('t-record').onclick = testRecord;
  $('t-mobile-audio').onclick = testMobileAudio;
  $('t-background').onclick = testBackground;
  $('t-local-app').onclick = testLocalApp;
  $('t-lna').onclick = testLna;
  $('t-notify').onclick = testNotify;
}

wire();
runProbe().catch((e) => log(`probe error: ${errText(e)}`));
