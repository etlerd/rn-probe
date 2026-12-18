/**
 * Ransom Notes game server (Google Apps Script web app).
 *
 * Holds the roster, the current round, the prompt deck, and saves each
 * player's finished note (PNG plus JSON) to a Drive folder.
 *
 * Setup: see SETUP.md. Change both passcodes before deploying.
 * The PROMPTS list below is generated from prompts.txt by build.py.
 */

const PASSCODE = 'PLAYER'; // typed or linked for players
const HOST_PASSCODE = 'HOST'; // host page only; never put in the player link
const FOLDER_NAME = 'RansomNotes';
const MAX_PLAYERS = 12;
const MAX_PNG_BASE64 = 14 * 1024 * 1024;

const PROMPTS = [
  "Describe the worst possible first date.",
  "Write the warning label for a haunted toaster.",
  "Explain to a toddler why we pay taxes.",
  "The last text message your dentist sent you.",
  "Your dating profile, written by your most chaotic friend.",
  "A motivational poster for people who just missed the bus.",
  "What the squirrels are plotting.",
  "An apology note from a goose.",
  "The worst thing to say at a funeral.",
  "Describe the smell of Monday.",
  "A one-star review of the moon.",
  "What your cat says about you behind your back.",
  "The finale of the worst reality show ever made.",
  "What the navigation app says when it finally gives up on you.",
  "A secret ingredient that ruins everything.",
  "Your villain origin story in one sentence.",
  "The real reason the chicken crossed the road.",
  "A fortune cookie with bad news.",
  "The slogan of a funeral home that is trying too hard.",
  "What you whisper to your plants when nobody is listening.",
  "A cease-and-desist letter from a raccoon.",
  "Describe the mood of a warehouse store on a Saturday afternoon.",
  "The most unhelpful clue in an escape room.",
  "The worst superpower, and its one benefit.",
  "A voicemail from your future self.",
  "The label on the mystery jar at the back of the fridge.",
  "What the bartender whispers to the guy who has had enough.",
  "An announcement from the airplane pilot that you never want to hear.",
  "The title of your autobiography and its first line.",
  "Complain about something petty, but with great dignity.",
  "A ransom note from a very polite kidnapper.",
  "How your emergency contact reacts when you call at three in the morning.",
  "What the internet password is hiding.",
  "Furniture assembly instructions written by someone who hates you.",
  "A conspiracy theory about pigeons.",
  "A haunted object in your house and what it wants.",
  "The worst thing to hear from a car mechanic.",
  "An excuse for being late that nobody believes.",
  "A wedding toast that goes terribly wrong.",
  "What the ghost in your apartment is complaining about.",
  "The first thing an attending physician says on a bad day.",
  "Describe your worst night on call.",
  "A warning label for a stethoscope that is too cold.",
  "A patient's chief complaint, as written by a poet.",
  "The medical history of a vampire.",
  "A discharge instruction that nobody should follow.",
  "What the cadaver thinks of anatomy lab.",
  "A pamphlet titled \"So You've Been Diagnosed with Main Character Syndrome.\"",
  "The strangest thing ever found during rounds.",
  "A pager message at four in the morning that ruins your life.",
  "What the resident learned the hard way about the cafeteria.",
  "A medical school application essay written by a goblin.",
  "The diagnosis for someone who cannot stop saying \"per my last email.\"",
  "An honest online review of the hospital parking garage.",
  "The worst bedside manner on record.",
  "Describe the sound of the call room mattress.",
  "What the medical student whispers when the attending asks a question.",
  "A new medical specialty that should exist.",
  "Side effects of this medication may include...",
  "The family asks, \"Is it serious?\" You say...",
  "A food-safety warning for a brand new snack.",
  "A rejected name for a new medication.",
  "An inspirational quote for third-year students.",
  "How to survive a twenty-eight-hour shift, by someone who did not.",
  "Pre-surgery instructions from a pirate.",
  "The sticky note left in the doctors' lounge.",
  "What the heart monitor says when no one is looking.",
  "The least comforting thing a surgeon can say before the procedure.",
  "A new hospital rule that causes chaos.",
  "Explain a scalpel to a medieval peasant.",
  "The hospital lost-and-found, in one terrifying sentence.",
  "The worst poster in a doctor's waiting room.",
  "A lab result you do not want to see.",
  "A radiology report on a haunted house.",
  "What a stethoscope hears when pressed against the moon.",
  "The headline of the worst news story of the year.",
  "A new holiday and how it is celebrated.",
  "A medieval knight's insult, updated for today.",
  "What the vending machine wants to confess.",
  "Your most embarrassing talent.",
  "A terrible name for a band, and their only hit.",
  "Describe the person who brings a ukulele to everything.",
  "An honest description of your morning coffee.",
  "Something you should never say to a judge.",
  "Wedding vows written by a lawyer.",
  "A breakup text from a houseplant.",
  "A wanted poster for a notorious snack thief.",
  "The surprising ingredient in grandma's famous recipe.",
  "A weather report for the end of the world.",
  "What the traffic cone has seen.",
  "A job interview answer that gets you hired anyway.",
  "Terrible advice from a self-help guru.",
  "A product that should never exist.",
  "What your browser history confesses.",
  "An alarming sentence for a babysitter to text.",
  "The first rule of the world's worst club.",
  "A bumper sticker for a very specific car.",
  "A retirement speech from a supervillain.",
  "The moment your horoscope gets way too specific.",
  "What to scream on a roller coaster instead of \"ahh.\""
];

const EMPTY_STATE = {
  phase: 'idle', // idle | playing | ended
  round: 0,
  startedAt: 0,
  durationSec: 0,
  prompt: '',
  roster: [], // { name, token, joinedAt, lastSeen, done, doneAt, doneRounds }
  used: [], // indices of prompts already played; survives New Game
};

/** Run ONCE from the editor: creates the Drive folder and authorizes access. */
function setup() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  PropertiesService.getScriptProperties().setProperty('folderId', folder.getId());
  Logger.log('Folder ready: ' + folder.getUrl() + ' | prompts loaded: ' + PROMPTS.length);
}

/* ------------------------------------------------------------- entry points */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.pass !== PASSCODE) return out({ ok: false, error: 'bad passcode' });
  try {
    switch (p.action) {
      case 'ping':
        return out({ ok: true, serverNow: Date.now() });
      case 'poll':
        return out({ ok: true, serverNow: Date.now(), state: view(getState()) });
      default:
        return out({ ok: false, error: 'unknown action' });
    }
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  let b;
  try {
    b = JSON.parse(e.postData.contents);
  } catch (err) {
    return out({ ok: false, error: 'bad json' });
  }
  if (b.pass !== PASSCODE) return out({ ok: false, error: 'bad passcode' });
  try {
    switch (b.action) {
      case 'ping':
        return out({ ok: true, serverNow: Date.now() });
      case 'join':
        return out(join(b));
      case 'upload':
        return out(upload(b));
      case 'rename':
        return out(rename(b));
      case 'start':
      case 'end':
      case 'newgame':
      case 'resetprompts':
      case 'kick':
        if (b.host !== HOST_PASSCODE) return out({ ok: false, error: 'bad host passcode' });
        return out(hostAction(b));
      default:
        return out({ ok: false, error: 'unknown action' });
    }
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

/* -------------------------------------------------------------------- state */

/** Anything saved by an older version of this script (such as the probe) is discarded. */
function normalize(s) {
  if (!s || typeof s !== 'object' || !s.phase || !Array.isArray(s.roster) || !Array.isArray(s.used)) {
    return JSON.parse(JSON.stringify(EMPTY_STATE));
  }
  return s;
}

function getState() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('state');
  if (cached) return normalize(JSON.parse(cached));
  const raw = PropertiesService.getScriptProperties().getProperty('state');
  const s = normalize(raw ? JSON.parse(raw) : null);
  cache.put('state', JSON.stringify(s), 21600);
  return s;
}

/** Optional: run from the editor to wipe players, round and used prompts. */
function resetAll() {
  PropertiesService.getScriptProperties().deleteProperty('state');
  CacheService.getScriptCache().remove('state');
}

function setState(s) {
  const json = JSON.stringify(s);
  PropertiesService.getScriptProperties().setProperty('state', json);
  CacheService.getScriptCache().put('state', json, 21600);
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/** A round whose time ran out counts as ended even though nothing wrote that down. */
function effectivePhase(s, now) {
  if (s.phase === 'playing' && now >= s.startedAt + s.durationSec * 1000) return 'ended';
  return s.phase;
}

/** What every phone and the host page receive. No tokens. */
function view(s) {
  return {
    phase: effectivePhase(s, Date.now()),
    round: s.round,
    startedAt: s.startedAt,
    durationSec: s.durationSec,
    prompt: s.prompt,
    roster: s.roster.map(function (r) {
      return { name: r.name, done: !!r.done };
    }),
    promptsUsed: s.used.length,
    promptsTotal: PROMPTS.length,
  };
}

function cleanName(s) {
  return String(s || '')
    .replace(/[\u0000-\u001f<>]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 16);
}

/** Filename-safe form of a name. */
function fileName(s) {
  return String(s || '')
    .replace(/[^A-Za-z0-9_-]/g, '_')
    .slice(0, 24);
}

/* ------------------------------------------------------------------- players */

function join(b) {
  const name = cleanName(b.name);
  const token = String(b.token || '').slice(0, 64);
  if (!name || !token) return { ok: false, error: 'name and token required' };
  return withLock(function () {
    const s = getState();
    const existing = s.roster.filter(function (r) {
      return r.name.toLowerCase() === name.toLowerCase();
    })[0];
    if (existing) {
      if (existing.token !== token) return { ok: false, error: 'name taken' };
      existing.lastSeen = Date.now();
    } else {
      if (s.roster.length >= MAX_PLAYERS) return { ok: false, error: 'game full' };
      s.roster.push({ name: name, token: token, joinedAt: Date.now(), lastSeen: Date.now(), done: false });
    }
    setState(s);
    return { ok: true, serverNow: Date.now(), name: existing ? existing.name : name };
  });
}

/** A player changes their own name. Their notes and submitted status stay with them. */
function rename(b) {
  const name = cleanName(b.newName);
  const token = String(b.token || '');
  if (!name) return { ok: false, error: 'name required' };
  if (!token) return { ok: false, error: 'not in this game' };
  return withLock(function () {
    const s = getState();
    const me = s.roster.filter(function (r) {
      return r.token === token;
    })[0];
    if (!me) return { ok: false, error: 'not in this game' };
    const taken = s.roster.some(function (r) {
      return r !== me && r.name.toLowerCase() === name.toLowerCase();
    });
    if (taken) return { ok: false, error: 'name taken' };
    me.name = name;
    me.lastSeen = Date.now();
    setState(s);
    return { ok: true, serverNow: Date.now(), name: name };
  });
}

function getFolder() {
  const id = PropertiesService.getScriptProperties().getProperty('folderId');
  if (!id) throw new Error('Run setup() once in the Apps Script editor first');
  return DriveApp.getFolderById(id);
}

function upload(b) {
  if (!b.png || typeof b.png !== 'string') return { ok: false, error: 'png required' };
  if (b.png.length > MAX_PNG_BASE64) return { ok: false, error: 'png too large' };
  const s0 = getState();
  const me = s0.roster.filter(function (r) {
    return r.token === b.token; // the token is secret; the name may have changed since
  })[0];
  if (!me) return { ok: false, error: 'not in this game' };
  // Earlier rounds are accepted too: a phone that was asleep when time ran out
  // sends its note when it wakes, which may be after the next round has started.
  const round = Number(b.round);
  if (!s0.round || !(round >= 1 && round <= s0.round)) return { ok: false, error: 'wrong round' };
  const already = (me.doneRounds || []).indexOf(round) >= 0 || (round === s0.round && me.done);
  if (already) return { ok: true, already: true, serverNow: Date.now() };

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HHmmss');
  const base = 'R' + ('0' + round).slice(-2) + '_' + fileName(me.name) + '_' + stamp;
  const folder = getFolder();
  const bytes = Utilities.base64Decode(b.png);
  folder.createFile(Utilities.newBlob(bytes, 'image/png', base + '.png'));
  folder.createFile(
    Utilities.newBlob(String(b.json || '{}').slice(0, 50000), 'application/json', base + '.json')
  );
  withLock(function () {
    const s = getState();
    const r = s.roster.filter(function (x) {
      return x.token === me.token;
    })[0];
    if (r) {
      r.doneRounds = (r.doneRounds || []).concat([round]).slice(-100);
      if (round === s.round) {
        r.done = true;
        r.doneAt = Date.now();
      }
      setState(s);
    }
  });
  return { ok: true, serverNow: Date.now(), filename: base + '.png', bytes: bytes.length, late: round !== s0.round };
}

/* ---------------------------------------------------------------------- host */

function hostAction(b) {
  return withLock(function () {
    const s = getState();
    const now = Date.now();
    switch (b.action) {
      case 'start': {
        if (effectivePhase(s, now) === 'playing') return { ok: false, error: 'a round is in progress' };
        if (!s.roster.length) return { ok: false, error: 'no players have joined' };
        let pool = [];
        for (let i = 0; i < PROMPTS.length; i++) if (s.used.indexOf(i) < 0) pool.push(i);
        let recycled = false;
        if (!pool.length) {
          s.used = [];
          recycled = true;
          for (let i = 0; i < PROMPTS.length; i++) pool.push(i);
        }
        const idx = pool[Math.floor(Math.random() * pool.length)];
        s.used.push(idx);
        s.prompt = PROMPTS[idx];
        s.round += 1;
        s.startedAt = now;
        s.durationSec = Math.max(1, Math.min(600, Number(b.durationSec) || 90));
        s.phase = 'playing';
        s.roster.forEach(function (r) {
          r.done = false;
          delete r.doneAt;
        });
        setState(s);
        return { ok: true, serverNow: now, round: s.round, recycled: recycled };
      }
      case 'end':
        if (effectivePhase(s, now) === 'playing') {
          s.phase = 'ended';
          setState(s);
        }
        return { ok: true, serverNow: now };
      case 'newgame': {
        const used = s.used;
        const fresh = JSON.parse(JSON.stringify(EMPTY_STATE));
        fresh.used = used;
        setState(fresh);
        return { ok: true, serverNow: now };
      }
      case 'resetprompts':
        s.used = [];
        setState(s);
        return { ok: true, serverNow: now };
      case 'kick': {
        const name = String(b.name || '');
        s.roster = s.roster.filter(function (r) {
          return r.name !== name;
        });
        setState(s);
        return { ok: true, serverNow: now };
      }
    }
    return { ok: false, error: 'unknown host action' };
  });
}

/* ------------------------------------------------------------------- helpers */

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}