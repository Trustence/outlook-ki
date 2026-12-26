/* global Office */
import { askOpenAI, ChatError } from './openai.js';

const MAX_MAIL_CHARS = 40_000;
const MAX_HISTORY = 20;

const DEFAULTS = {
  schluessel: '',
  modell: 'gpt-6.1-terra',
  stil: 'Freundlich, klar und professionell. Sie-Form, außer die bisherige Korrespondenz verwendet das Du.',
  wissen: '',
  gruss: true,
};

// use: 'reply' öffnet den fertigen Text sofort als Antwort, 'replyAll' an alle, 'insert' setzt ihn in den Entwurf.
const ACTIONS = {
  read: [
    { label: 'Antworten', prompt: 'Schreibe eine passende Antwort auf diese E-Mail.', use: 'reply', primary: true },
    { label: 'Allen antworten', prompt: 'Schreibe eine passende Antwort an alle Beteiligten dieser E-Mail.', use: 'replyAll', when: hasSeveralRecipients },
    { label: 'Zusagen', prompt: 'Schreibe eine kurze, freundliche Zusage auf diese E-Mail.', use: 'reply' },
    { label: 'Absagen', prompt: 'Schreibe eine kurze, freundliche Absage auf diese E-Mail. Erfinde keinen Grund.', use: 'reply' },
    { label: 'Zusammenfassen', prompt: 'Fasse diese E-Mail in wenigen kurzen Punkten zusammen.' },
    { label: 'Aufgaben finden', prompt: 'Welche Aufgaben, Fragen und Fristen ergeben sich für mich aus dieser E-Mail?' },
  ],
  compose: [
    { label: 'Antwort schreiben', prompt: 'Schreibe eine passende Antwort auf die E-Mail, die unten in meinem Entwurf zitiert ist. Gib nur meinen neuen Text aus, nicht das Zitat. Wenn ein Text markiert ist, sind das meine Stichworte für die Antwort.', use: 'insert', primary: true, when: isReplyDraft },
    { label: 'E-Mail schreiben', fill: 'Schreibe eine E-Mail an … wegen …' },
    { label: 'Verbessern', prompt: 'Verbessere Stil und Rechtschreibung meines Textes, ohne den Inhalt zu ändern. Wenn ein Text markiert ist, bearbeite nur diesen.' },
    { label: 'Kürzen', prompt: 'Kürze meinen Text auf das Wesentliche. Wenn ein Text markiert ist, bearbeite nur diesen.' },
    { label: 'Auf Englisch', prompt: 'Übersetze meinen Text in natürliches Geschäftsenglisch. Wenn ein Text markiert ist, bearbeite nur diesen.' },
  ],
  none: [{ label: 'E-Mail schreiben', fill: 'Schreibe eine E-Mail an … wegen …' }],
};

const $ = (id) => document.getElementById(id);
let settings = { ...DEFAULTS };
let chat = [];
let mode = 'none';
let running = null;

// --- Outlook-Zugriff ---------------------------------------------------------

const call = (target, method, ...args) =>
  new Promise((resolve, reject) => {
    target[method](...args, (result) =>
      result.status === Office.AsyncResultStatus.Succeeded ? resolve(result.value) : reject(result.error));
  });

const currentItem = () => Office.context?.mailbox?.item ?? null;
const detectMode = (item) => (!item ? 'none' : typeof item.subject === 'string' ? 'read' : 'compose');
function hasSeveralRecipients(item) {
  return (item.to?.length ?? 0) + (item.cc?.length ?? 0) > 1;
}
// Neue E-Mails haben noch keine Konversation, Antworten schon.
function isReplyDraft(item) {
  return Boolean(item.conversationId);
}
const person = (p) => (p ? [p.displayName, p.emailAddress && `<${p.emailAddress}>`].filter(Boolean).join(' ') : '');

async function readMail() {
  const item = currentItem();
  if (!item) return null;
  const isRead = detectMode(item) === 'read';
  const body = await call(item.body, 'getAsync', Office.CoercionType.Text);
  const mail = {
    modus: isRead ? 'read' : 'compose',
    betreff: isRead ? item.subject : await call(item.subject, 'getAsync'),
    von: isRead ? person(item.from) : '',
    an: (isRead ? item.to : await call(item.to, 'getAsync')).map(person).join('; '),
    markiert: '',
    text: body.slice(0, MAX_MAIL_CHARS),
    gekuerzt: body.length > MAX_MAIL_CHARS,
    anhaenge: isRead && (item.attachments ?? []).some((a) => !a.isInline),
  };
  if (!isRead) {
    // Ohne Markierung oder mit Cursor im Betreff melden manche Outlook-Versionen einen Fehler.
    const selection = await call(item, 'getSelectedDataAsync', Office.CoercionType.Text).catch(() => null);
    if (selection?.sourceProperty === 'body') mail.markiert = (selection.data ?? '').slice(0, MAX_MAIL_CHARS);
  }
  return mail;
}

function splitSubject(text) {
  const match = /^\s*(?:Betreff|Subject):[ \t]*(.+?)[ \t]*(?:\r?\n)+/i.exec(text);
  return match ? { subject: match[1], body: text.slice(match[0].length) } : { subject: '', body: text };
}

// Schrift der Signatur. Ohne Angabe nimmt das klassische Outlook Aptos 12.
const FONT = 'font-family:Arial,sans-serif;font-size:11pt';

// KI-Text wird immer maskiert, damit nie fremdes HTML in eine E-Mail gelangt.
function toHtml(text) {
  const escaped = text.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  return `<div style="${FONT}">${escaped.replace(/\r?\n/g, '<br>')}</div>`;
}

// Steht der Cursor nicht im Text, verwirft das neue Outlook die Einfügung und meldet trotzdem Erfolg.
// Deshalb wird nachgelesen, ob der Text angekommen ist, und sonst an den Anfang der E-Mail gesetzt.
class InsertError extends Error {}
const compact = (text) => text.replace(/\s+/g, '');

async function insertIntoDraft(text) {
  const item = currentItem();
  const { subject, body } = splitSubject(text);
  const type = await call(item.body, 'getTypeAsync');
  const content = type === Office.CoercionType.Html ? toHtml(body) : body;
  const readBody = async () => compact(await call(item.body, 'getAsync', Office.CoercionType.Text));
  const before = await readBody();
  const arrived = async () => {
    for (const pause of [0, 300, 700]) {
      await new Promise((resolve) => setTimeout(resolve, pause));
      const now = await readBody();
      if (now !== before || now.includes(compact(body))) return true;
    }
    return false;
  };

  await call(item.body, 'setSelectedDataAsync', content, { coercionType: type });
  if (!(await arrived())) {
    await call(item.body, 'prependAsync', content, { coercionType: type });
    if (!(await arrived())) {
      throw new InsertError('Outlook hat den Text nicht übernommen. Klicke in den Text der E-Mail und dann hier noch einmal auf „Einfügen“.');
    }
  }
  if (subject && !(await call(item.subject, 'getAsync')).trim()) await call(item.subject, 'setAsync', subject);
}

// Outlook im Browser öffnet Antworten in einem neuen Fenster. Blockiert der Browser es, erfährt das Add-in davon nichts.
const POPUP_HINT = 'Siehst du kein neues Fenster? Dann hat der Browser es blockiert: Klicke unter dem Text auf den passenden Antworten-Knopf oder erlaube Pop-ups für Outlook.';
const opened = (text) => (Office.context?.mailbox?.diagnostics?.hostName === 'OutlookWebApp' ? `${text} ${POPUP_HINT}` : text);

const USES = {
  reply: { run: (text) => currentItem().displayReplyForm(toHtml(splitSubject(text).body)), done: () => opened('Antwort fertig. Bitte prüfen und selbst senden.') },
  replyAll: { run: (text) => currentItem().displayReplyAllForm(toHtml(splitSubject(text).body)), done: () => opened('Antwort an alle fertig. Bitte prüfen und selbst senden.') },
  insert: { run: insertIntoDraft, done: () => 'Antwort eingefügt. Bitte prüfen und selbst senden.' },
};

async function copy(text) {
  try {
    await navigator.clipboard.writeText(text);
  } catch {
    const area = document.createElement('textarea');
    area.value = text;
    document.body.append(area);
    area.select();
    const ok = document.execCommand('copy');
    area.remove();
    if (!ok) throw new Error('Kopieren nicht möglich');
  }
}

// --- Einstellungen: liegen nur im Speicher dieser Outlook-Variante ------------

const storageKey = () => `${Office.context?.partitionKey ?? ''}ki-assistent`;

function loadSettings() {
  try {
    settings = { ...DEFAULTS, ...JSON.parse(localStorage.getItem(storageKey()) ?? '{}') };
  } catch {
    settings = { ...DEFAULTS };
  }
}

function storeSettings() {
  try {
    localStorage.setItem(storageKey(), JSON.stringify(settings));
    return true;
  } catch {
    return false;
  }
}

function showSettings(show) {
  $('settings').hidden = !show;
  document.body.classList.toggle('settings-open', show);
  $('toggle-settings').textContent = show ? 'Schließen' : 'Einstellungen';
  if (!show) return;
  $('api-key').value = '';
  $('key-hint').textContent = settings.schluessel
    ? 'Ein Schlüssel ist gespeichert. Leer lassen, um ihn zu behalten.'
    : 'Beginnt mit „sk-“. Er wird nur in dieser Outlook-Variante gespeichert.';
  $('remove-key').hidden = !settings.schluessel;
  $('model').value = settings.modell;
  $('style').value = settings.stil;
  $('knowledge').value = settings.wissen;
  $('closing').checked = settings.gruss;
}

function saveSettings() {
  const key = $('api-key').value.trim();
  if (key && !/^sk-[\x21-\x7e]+$/.test(key)) {
    return setStatus('Das sieht nicht nach einem OpenAI-Schlüssel aus. Er beginnt mit „sk-“.', true);
  }
  settings = {
    schluessel: key || settings.schluessel,
    modell: $('model').value,
    stil: $('style').value.trim(),
    wissen: $('knowledge').value.trim(),
    gruss: $('closing').checked,
  };
  const stored = storeSettings();
  showSettings(false);
  setStatus(
    stored ? 'Einstellungen gespeichert.' : 'Der Browser blockiert das Speichern. Die Einstellungen gelten nur, bis du den Bereich schließt.',
    !stored,
  );
}

// --- Oberfläche ---------------------------------------------------------------

function setStatus(text, isError = false) {
  $('status').textContent = text;
  $('status').hidden = !text;
  $('status').classList.toggle('error', isError);
}

function setBusy(busy) {
  $('send').disabled = busy;
  for (const button of $('actions').children) button.disabled = busy;
}

function toolButton(label, run, done) {
  const button = document.createElement('button');
  button.type = 'button';
  button.textContent = label;
  button.addEventListener('click', async () => {
    try {
      await run();
      setStatus(done);
    } catch (error) {
      console.error(error);
      setStatus(error instanceof InsertError ? error.message : `„${label}“ hat nicht funktioniert. Nutze „Kopieren“ und füge den Text selbst ein.`, true);
    }
  });
  return button;
}

function showMessage(role, text, note) {
  const box = document.createElement('div');
  box.className = `message ${role}`;
  const content = document.createElement('div');
  content.className = 'text';
  content.textContent = text;
  box.append(content);

  if (role === 'assistant') {
    const tools = document.createElement('div');
    tools.className = 'tools';
    const { subject, body } = splitSubject(text);
    if (mode === 'compose') {
      tools.append(toolButton('Einfügen', () => insertIntoDraft(text), 'Text eingefügt.'));
    } else {
      if (mode === 'read') {
        const item = currentItem();
        tools.append(
          toolButton('Antworten', () => item.displayReplyForm(toHtml(body)), 'Antwort wird geöffnet.'),
          toolButton('Allen antworten', () => item.displayReplyAllForm(toHtml(body)), 'Antwort an alle wird geöffnet.'),
        );
      }
      const openNew = () => Office.context.mailbox.displayNewMessageForm({ subject, htmlBody: toHtml(body) });
      if (Office.context?.mailbox) tools.append(toolButton('Neue E-Mail', openNew, 'Neuer Entwurf geöffnet.'));
    }
    tools.append(toolButton('Kopieren', () => copy(text), 'Text kopiert.'));
    box.append(tools);
  }
  if (note) {
    const p = document.createElement('p');
    p.className = 'note';
    p.textContent = note;
    box.append(p);
  }
  $('messages').append(box);
  box.scrollIntoView({ block: 'start' });
  return box;
}

function showActions() {
  const item = currentItem();
  $('actions').replaceChildren(
    ...ACTIONS[mode].filter((action) => !action.when || action.when(item)).map((action) => {
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = action.label;
      button.classList.toggle('primary', Boolean(action.primary));
      button.addEventListener('click', () => {
        if (action.use) {
          // Was schon im Textfeld steht, gilt als Vorgabe für die Antwort.
          const hint = $('prompt').value.trim();
          if (!$('include-mail').checked) {
            return setStatus('Für eine Antwort muss die KI die E-Mail kennen. Setze dafür den Haken „E-Mail-Inhalt an OpenAI mitsenden“.', true);
          }
          return ask(hint ? `${action.prompt} Meine Vorgabe: ${hint}` : action.prompt, action.use, hint);
        }
        if (action.prompt) return ask(action.prompt);
        $('prompt').value = action.fill;
        $('prompt').focus();
      });
      return button;
    }),
  );
}

// Ein Klick auf den Hinweis über dem Text (antwortvorschlag.js) öffnet diesen Bereich und soll sofort eine Antwort schreiben.
// Outlook liefert die Startangabe auch beim erneuten Öffnen, deshalb gilt jede nur einmal. Sonst stünde der Text doppelt da.
async function startFromSuggestion() {
  const item = currentItem();
  if (mode !== 'compose' || !item.getInitializationContextAsync) return;
  const context = await call(item, 'getInitializationContextAsync').catch(() => '');
  const id = /antwortStarten\W+(\d+)/.exec(typeof context === 'string' ? context : JSON.stringify(context))?.[1];
  const usedKey = `${storageKey()}-gestartet`;
  if (!id || localStorage.getItem(usedKey) === id) return;
  localStorage.setItem(usedKey, id);
  item.notificationMessages.removeAsync('antwortvorschlag', () => {});
  const reply = ACTIONS.compose.find((action) => action.primary);
  await ask(reply.prompt, reply.use, '');
}

// Beim Wechsel der E-Mail beginnt der Chat neu, damit keine Inhalte zwischen Kontakten vermischt werden.
function onItemChanged() {
  running?.abort();
  running = null;
  chat = [];
  $('messages').replaceChildren();
  setStatus('');
  const item = currentItem();
  mode = detectMode(item);
  $('mail-subject').textContent =
    mode === 'none' ? 'Keine E-Mail ausgewählt' : mode === 'read' ? item.subject || '(ohne Betreff)' : 'Entwurf';
  $('mail-sender').textContent = mode === 'read' ? person(item.from) : '';
  showActions();
  setBusy(false);
}

async function applyAnswer(use, text) {
  try {
    await USES[use].run(text);
    setStatus(USES[use].done());
  } catch (error) {
    console.error(error);
    setStatus(error instanceof InsertError ? error.message : 'Der Entwurf konnte nicht geöffnet werden. Nutze die Knöpfe unter dem Text.', true);
  }
}

// --- Chat ---------------------------------------------------------------------

async function ask(prompt, use, typed = prompt) {
  if (running) return;
  if (!settings.schluessel) {
    $('prompt').value = typed;
    showSettings(true);
    return setStatus('Bitte zuerst den OpenAI-Schlüssel eingeben.', true);
  }

  const request = new AbortController();
  running = request;
  setBusy(true);
  setStatus('Einen Moment, der Text wird erstellt …');
  const question = showMessage('user', prompt);
  $('prompt').value = '';

  try {
    const email = $('include-mail').checked ? await readMail() : null;
    if (request.signal.aborted) return;
    const answer = await askOpenAI({
      settings,
      nutzer: Office.context?.mailbox?.userProfile?.displayName ?? '',
      email,
      verlauf: [...chat, { role: 'user', text: prompt }].slice(-MAX_HISTORY),
      signal: request.signal,
    });
    if (request.signal.aborted) return;

    chat.push({ role: 'user', text: prompt }, { role: 'assistant', text: answer.text });
    const notes = [
      answer.abgeschnitten && 'Die Antwort wurde wegen ihrer Länge abgeschnitten.',
      email?.gekuerzt && 'Die E-Mail war sehr lang. Nur der Anfang wurde berücksichtigt.',
      mode === 'compose' && !use && '„Einfügen“ setzt den Text an die Cursorposition, sonst an den Anfang der E-Mail. Markiere vorher den alten Text, um ihn zu ersetzen.',
    ].filter(Boolean);
    showMessage('assistant', answer.text, notes.join(' '));
    setStatus('');
    if (use) await applyAnswer(use, answer.text);
  } catch (error) {
    if (request.signal.aborted) return;
    const known = error instanceof ChatError;
    if (!known) console.error(error);
    question.remove();
    $('prompt').value = typed;
    if (known && (error.code === 'schluessel' || error.code === 'modell')) showSettings(true);
    setStatus(known ? error.message : 'Die E-Mail konnte nicht gelesen werden. Bitte noch einmal versuchen.', true);
  } finally {
    if (running === request) {
      running = null;
      setBusy(false);
    }
  }
}

// --- Start --------------------------------------------------------------------

Office.onReady(() => {
  $('toggle-settings').addEventListener('click', () => {
    setStatus('');
    showSettings($('settings').hidden);
  });
  $('settings').addEventListener('submit', (event) => {
    event.preventDefault();
    saveSettings();
  });
  $('remove-key').addEventListener('click', () => {
    settings.schluessel = '';
    const stored = storeSettings();
    showSettings(true);
    setStatus(stored ? 'Schlüssel aus dieser Outlook-Variante entfernt.' : 'Der Schlüssel konnte nicht aus dem Speicher entfernt werden.', !stored);
  });
  $('chat').addEventListener('submit', (event) => {
    event.preventDefault();
    const prompt = $('prompt').value.trim();
    if (prompt) ask(prompt);
  });
  $('prompt').addEventListener('keydown', (event) => {
    if (event.key === 'Enter' && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      $('chat').requestSubmit();
    }
  });

  Office.context?.mailbox?.addHandlerAsync?.(Office.EventType.ItemChanged, onItemChanged);
  loadSettings();
  onItemChanged();
  if (!settings.schluessel) showSettings(true);
  startFromSuggestion().catch((error) => console.error(error));
});
