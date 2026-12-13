// Profile emojis: the three sets people pick from, and the name-based default
// everyone gets until they pick (same name, same emoji, on every screen).

export const EMOJI_SETS = {
  Food: ["🍕", "🍔", "🌮", "🍣", "🍩", "🍪", "🍓", "🍉", "🍌", "🥑", "🍜", "🥐", "🧁", "🍿", "🥨", "🍦", "🍒", "🥕", "🍋", "🥥"],
  Sports: ["⚽", "🏀", "🏈", "⚾", "🎾", "🏐", "🏉", "🎱", "🏓", "🏸", "🏒", "⛳", "🥊", "🛹", "🏄", "🚴", "⛷️", "🏆", "🥇", "🎯"],
  Tech: ["💻", "🖥️", "⌨️", "🖱️", "📱", "🔌", "🔋", "💾", "📡", "🛰️", "🤖", "🚀", "🧪", "🔭", "🎧", "📷", "🕹️", "💡", "🧲", "⚙️"],
};

export const ALL_EMOJIS = [...EMOJI_SETS.Food, ...EMOJI_SETS.Sports, ...EMOJI_SETS.Tech];

export const nameKey = (name) => String(name ?? "").trim().toLowerCase();

export const pickKey = (role, name) => `${role}:${nameKey(name)}`;

export function defaultEmoji(name) {
  let h = 0;
  for (const ch of nameKey(name)) h = (h * 31 + ch.codePointAt(0)) >>> 0;
  return ALL_EMOJIS[h % ALL_EMOJIS.length];
}

// Stored pick for that role; with no role (e.g. the @mention list), the tester pick, then the developer pick.
export function emojiFor(picks, name, role = null) {
  const p = picks || {};
  if (role) return p[pickKey(role, name)] || defaultEmoji(name);
  return p[pickKey("tester", name)] || p[pickKey("dev", name)] || defaultEmoji(name);
}

export function randomEmoji(current) {
  const pool = ALL_EMOJIS.filter((e) => e !== current);
  return pool[Math.floor(Math.random() * pool.length)];
}
