// Discussion threads: wording and rules shared by the screens (no React, no Supabase here).
// The database enforces the same rules (discussion-threads.sql); these only decide what to show.

export const EDIT_WINDOW_MS = 5 * 60 * 1000;
export const MAX_BODY = 4000;

const TESTER_WORDS = { Pass: 'Pass', Fail: 'Fail', Blocked: 'Blocked', 'Needs Review': 'Needs review' };
const DEV_WORDS = {
  in_progress: 'started fixing',
  'fixed:not_merged': 'marked Fixed (not merged yet)',
  'fixed:ready': 'marked Fixed, ready to re-test',
  cleared: 'removed their fix mark',
};

// "Tess marked Fail", "Ravi marked Fixed, ready to re-test", …
export function systemLineText(msg) {
  const who = msg?.author_name || 'Someone';
  const body = String(msg?.body || '');
  if (msg?.author_role === 'dev') return `${who} ${DEV_WORDS[body] || 'updated the fix status'}`;
  if (body === 'Not Tested') return `${who} cleared the result`;
  return `${who} marked ${TESTER_WORDS[body] || body}`;
}

const isOwnLiveMessage = (msg, myUserId) =>
  !!msg && msg.kind === 'message' && !msg.deleted_at && !!myUserId && msg.author_user_id === myUserId;

export function canEdit(msg, myUserId, nowMs) {
  return isOwnLiveMessage(msg, myUserId) && nowMs - Date.parse(msg.created_at) < EDIT_WINDOW_MS;
}

export function canDelete(msg, myUserId) {
  return isOwnLiveMessage(msg, myUserId);
}

// Error text to show, or null when the message can be posted.
export function validateBody(text) {
  const t = String(text ?? '');
  if (!/\S/.test(t)) return 'Write a message first.';
  if (t.length > MAX_BODY) return 'Keep it under 4,000 characters.';
  return null;
}

// Rows from discussion_unread() → { testCaseId: count }.
export function unreadMap(rows) {
  return Object.fromEntries((rows || []).map((r) => [r.test_case_id, r.unread]));
}

// @mentions (moved from test-case-collaborator.jsx, unchanged). A mention only counts once something
// follows the name (a space, punctuation or a new line), so half-typed names like "@Sam" don't ping.
const escapeRe = (e) => e.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
export const mentionCount = (e, t) => {
  if (!e || !e.includes('@')) return 0;
  const a = new RegExp(`(^|[^\\w@])@${escapeRe(t)}(?=[^\\w])`, 'gi');
  return (e.match(a) || []).length;
};
export const newlyMentioned = (e, t, a) => a.filter((r) => mentionCount(t, r) > mentionCount(e, r));

// Export ("Include discussion"): one line per message, oldest first; deleted messages left out.
const defaultExportDate = (iso) =>
  new Date(iso).toLocaleString('en-GB', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
export function discussionExportLines(rows, fmtDate = defaultExportDate) {
  return [...(rows || [])]
    .filter((m) => !m.deleted_at)
    .sort((a, b) => Date.parse(a.created_at) - Date.parse(b.created_at))
    .map((m) =>
      m.kind === 'system'
        ? `${systemLineText(m)} (${fmtDate(m.created_at)})`
        : `${m.author_name} (${m.author_role === 'dev' ? 'Developer' : 'Tester'}), ${fmtDate(m.created_at)}: ${m.body}`,
    );
}

// ── Chat column and new-message pop-ups ─────────────────────────────────────

export const POPUP_PREF_KEY = 'uat-pro-discussion-popups'; // "off" = no pop-ups (per browser)
export const CHAT_HIDDEN_KEY = 'uat-pro-chat-hidden'; // "1" = show the chat as a panel even on wide screens
export const CHAT_MIN_WIDTH = 1400; // narrower screens get the slide-out panel

// Where the discussion goes: a column beside the test, or a slide-out panel.
export const chatMode = ({ phone, wide, hidden }) => (!phone && wide && !hidden ? 'column' : 'panel');

// Pop up a new message unless it's mine, not a real message, or already on screen.
export const shouldPopup = (msg, { myUserId, currentTestId, chatVisible, enabled }) =>
  !!enabled &&
  msg?.kind === 'message' &&
  !msg.deleted_at &&
  msg.author_user_id !== myUserId &&
  !(msg.test_case_id === currentTestId && chatVisible);

const SNIPPET = 60;
const snippet = (body) => {
  const s = String(body || '').replace(/\s+/g, ' ').trim();
  return s.length > SNIPPET ? `${s.slice(0, SNIPPET)}…` : s;
};

// "Tess on T-4: login still fails" for one message; "3 new messages on T-4, T-7" for several.
export const popupText = (items, labelOf) => {
  if (items.length === 1) {
    const [m] = items;
    return `${m.author_name} on ${labelOf(m.test_case_id)}: ${snippet(m.body)}`;
  }
  const labels = [...new Set(items.map((m) => m.test_case_id))].map(labelOf);
  return `${items.length} new messages on ${labels.join(', ')}`;
};

// Where the pop-up goes so it never covers an open chat: beside the panel, or at the top on phones.
export const popupSpot = ({ mode, open, phone }) => (mode === 'panel' && open ? (phone ? 'top' : 'left') : 'center');

// What a key press in the message box does: 'send', 'newline', or null (leave it to the browser).
// Enter sends; Cmd/Ctrl/Shift+Enter adds a new line. On touch screens Enter stays a new line
// (Post sends), and never act mid-composition (e.g. picking a character in a Japanese IME).
export const composerKey = ({ key, meta, ctrl, shift, composing, touch, keyCode }) => {
  // Safari reports isComposing=false on the Enter that confirms a character; keyCode 229 gives it away.
  if (key !== 'Enter' || composing || keyCode === 229 || touch) return null;
  return meta || ctrl || shift ? 'newline' : 'send';
};

// Slack-style stacking: a message starts a new group (with its own name line) unless the one
// before it is a message by the same person, in the same role, under 5 minutes earlier.
export const GROUP_GAP_MS = 5 * 60 * 1000;
export const startsGroup = (prev, msg) =>
  !prev ||
  prev.kind !== 'message' ||
  msg.kind !== 'message' ||
  prev.author_name !== msg.author_name ||
  prev.author_role !== msg.author_role ||
  new Date(msg.created_at) - new Date(prev.created_at) >= GROUP_GAP_MS;
