# Profile emoji (short design)

## Why
Fun, quick visual identity for people in a session. Each person gets an emoji "profile picture" shown beside their name.

## What
- **Sets:** Food, Sports, Tech. About 20 emojis each.
- **Default:** no pick yet means a random emoji worked out from the name (same name gives the same emoji on every screen, for everyone). Nothing is stored until someone picks.
- **Change it:** main Options panel, new "Profile emoji" section at the top: current emoji, three tabs/rows (Food, Sports, Tech), and a "Surprise me" button. Picking saves straight away.
- **Shown in (only these):**
  1. Discussion messages, beside the author's name.
  2. Your own name in the sidebar footer.
  3. The @mention picker and the Pings list (beside the sender's name).
  - Not in tester tabs.
- **Look:** emoji inside a small circle with a soft tint background (user's call). Circle about 20px in compact spots (footer, mention list, pings), about 24px beside discussion names. Tint is a soft neutral; developers get the light developer tint already used for their label (my call).

## Approaches
- **A. New database table (picked).** Everyone sees each person's pick. Needs one SQL snippet pasted into live Supabase.
- B. Save in the browser only. No SQL, but only you would see your own pick; others see your default. Rejected: misses the point.
- C. Store on the session's testers/developers lists. Would need changing the people-list format used everywhere. Rejected: risky.

## Data
Table `profile_emojis(session_id, role ('tester'|'dev'), name, emoji, updated_at)`, primary key `(session_id, role, name)`.
- Read: anyone with a tester/dev seat in the session, or admin.
- Write: anyone with that role's seat in the session, or admin.
- Added to realtime so picks show up for others without a refresh.
- **Caveat (my call):** names aren't accounts, so the database can't check that you only change your own emoji. The app only lets you edit your own name in Options. Someone determined could change a teammate's emoji in the same session. Low harm, same trust model as names today.
- Names matched case-insensitively (stored lower-cased key), as the app already does for people.

## Lookup
`emojiFor(name, role)`: stored pick for that role, else the name-based default. The mention picker and pings only have names: use the tester pick if there is one, else the developer pick, else the default.

## Left to the builder
Exact emoji lists, the hashing method, Options layout details.

## Not doing
Custom images, emoji in tester tabs, per-session vs global profiles (it's per session, since people are per session).
