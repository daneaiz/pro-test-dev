# Discussion as a chat column — design (short)

Date: 2026-12-11. Builds on `2026-12-10-discussion-thread-design.md` (live).

## Why

Testers and developers need to see the conversation **while testing**. Today the thread sits at the
bottom of the Result column, below notes, screenshots and recordings, so it scrolls out of view and
the typing box moves with the page.

## What changes

Where and how the thread is shown, plus a pop-up for new messages on other tests, in the tester and developer test views. Messages, rules,
editing/deleting, status lines, @pings, unread badges in the test list and export stay as they are.
The Test Overview page stays without threads.

## Approaches considered

1. **Third column, always visible** — chosen by the user. Feels like a chat; costs width from Steps/Result.
2. **Slide-out panel** — chosen by the user for smaller/tablet screens only. Saves width, but easy to miss.
3. **Tabs inside the Result column** — rejected: you can't see your result and the chat together.

## Design

**Wide screens (desktop, about 1400px and wider):**

```
┌ list ┐┌─ Steps ──┐┌─ Result ──┐┌─ Discussion ──┐┌rail┐
│      ││          ││           ││ messages,     ││ 🔔 │
│      ││          ││           ││ newest at     ││ 📄 │
│      ││          ││           ││ bottom, own   ││    │
│      ││          ││           ││ scroll        ││    │
│      ││          ││           ││ [type here  ] ││    │
└──────┘└──────────┘└───────────┘└───────────────┘└────┘
```

- A full-height column (about 340px) between the test content and the existing right-hand icon rail
  (Pings / Read me / Sample files / About).
- Its message list scrolls on its own; the typing box stays fixed at the bottom.
- It opens scrolled to the newest message. New messages scroll it down if you were already at the
  bottom; if you'd scrolled up to read, it stays put.
- Steps and Result keep their two columns and become narrower.
- Panels from the rail (Pings, Read me…) still slide over the page, chat column included.

**Smaller screens (tablet, narrow laptop windows, below about 1400px):**

- No column. A **Discussion** button joins the right-hand icon rail, with a dot when this test has
  unread messages.
- It opens the thread in the same slide-out panel style as Read me and Pings.

**Phones:**

- A **Discussion** entry opens the thread as a bottom sheet, like the other phone panels.

**Reading and badges:** a thread counts as read when it is on screen: when the test opens on a wide
screen, or when the panel or sheet is opened on smaller screens.

**New-message pop-up (user request):**

- When someone else posts a message on a **different** test from the one on screen, a small pop-up
  appears in a corner, e.g. "Tess on T-4: login still fails…  · Open".
- Clicking **Open** jumps to that test. The pop-up disappears by itself after a few seconds.
- No pop-up for: your own messages, automatic status lines, or the test you're already looking at
  (it's in the chat column already). On smaller screens with the chat panel closed, the current
  test's messages do pop up, and **Open** opens the panel.
- The "N new" badge in the test list and @mention pings work as before.
- **Options** (the main Options panel) gets a switch "Pop-up for new messages", on by default. Like
  the other options there, it is remembered per browser.

## Builder's calls (Claude's proposals, open to correction)

- Breakpoint about 1400px and column width about 340px: below that width, Steps and Result get too
  narrow to read comfortably.
- On wide screens, a small "hide" button on the chat column switches to the slide-out panel. The
  browser remembers this choice, for anyone who wants the full width back. No drag-to-resize.
- The phone entry point goes wherever the phone view's other panel buttons live.
- If several messages arrive at once, they share one pop-up ("3 new messages on T-4, T-7").
  Pop-ups sit clear of the typing box and the right-hand icon rail. They appear on phones too.
