// UAT Collaborator (formerly Test Case Collaborator), editable source (Pro + Light editions).
// Rebuilt on 2026-09-25 from the live build (GitHub commit db05d95, 2 Jun 2026).
// Edit this file, then run `npm install` once and `npm run build` to produce index.html.
// Note: local variable names inside functions are short (e, t, a...) because they
// were recovered from the compiled app; component and helper names are descriptive.

import React, {
  Fragment,
  useCallback,
  createContext,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import * as ReactDOM from "react-dom/client";
import { createPortal } from "react-dom";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { Document, Packer, Paragraph, TextRun, HeadingLevel, ImageRun, ExternalHyperlink, BorderStyle } from "docx";
import { createClient } from "@supabase/supabase-js";
import {
  systemLineText, canEdit, canDelete, validateBody, unreadMap, mentionCount, newlyMentioned, discussionExportLines,
  chatMode, shouldPopup, popupText, popupSpot, POPUP_PREF_KEY, CHAT_HIDDEN_KEY, CHAT_MIN_WIDTH, composerKey, startsGroup,
} from "./discussion-logic.js";
import { testAddress, autoRole, LAST_ROLE_KEY, linkIdOf, pickerAddress, wantsPicker } from "./link-logic.js";
import { ALL_EMOJIS, nameKey, pickKey, emojiFor, randomEmoji } from "./profile-emoji.js";
import {
  Clock,
  CircleCheck,
  CircleX,
  CircleAlert,
  AlertTriangle,
  Paperclip,
  Image as ImageIcon,
  Circle as CircleIcon,
  Type,
  Lock,
  BookOpen,
  Play,
  RefreshCw,
  CircleHelp,
  ExternalLink,
  Check,
  Copy,
  PanelLeftClose,
  Search,
  X,
  Filter,
  Users,
  Eye,
  PanelLeftOpen,
  ChevronLeft,
  ChevronRight,
  Home,
  RotateCcw,
  Download,
  FileText,
  FileDown,
  Plus,
  Settings2,
  GripVertical,
  Pencil,
  Trash2,
  Upload,
  ArrowLeft,
  Monitor,
  GitBranch,
  Bell,
  AtSign,
  List,
  LayoutList,
  Sun,
  Moon,
  SlidersHorizontal,
  Link,
  Ellipsis,
  FileUp,
  Globe,
  ChevronUp,
  ChevronDown,
  Info, PanelRightClose, Pin, MessageSquare, Send,
} from "lucide-react";
var EDITION = "Pro";
// A test build can point at another Supabase project: APP_SUPABASE_URL=... APP_SUPABASE_KEY=... npm run build
var SUPABASE_URL = process.env.APP_SUPABASE_URL || "https://badylykbhmujmeaysixg.supabase.co";
var SUPABASE_KEY = process.env.APP_SUPABASE_KEY || "sb_publishable_lPrrkR3Nodq6LMOrgRnLAQ_6VgKXFkY";
var supabase = EDITION === "Pro" ? createClient(SUPABASE_URL, SUPABASE_KEY) : null;
// Every visitor gets an anonymous Supabase sign-in before the app loads any data. The database rules
// (security-upgrade.sql) then decide what this browser may see: entering a session code, the admin code
// or a report link is remembered against this sign-in. The sign-in is kept in this browser's storage.
var signInPromise = null;
var ensureSignedIn = () =>
  (signInPromise ||= (async () => {
    let { data } = await supabase.auth.getSession();
    if (data?.session) return;
    let { error } = await supabase.auth.signInAnonymously();
    if (error) throw error;
  })().catch((err) => {
    signInPromise = null;
    throw err;
  }));
// Session row as the admin sees it: codes and report key come from session_secrets (admins only).
var withSecrets = async (rows) => {
  let list = Array.isArray(rows) ? rows : rows ? [rows] : [];
  if (!list.length) return rows;
  let { data } = await supabase
    .from("session_secrets")
    .select("session_id, tester_code, developer_code, report_key")
    .in("session_id", list.map((s) => s.id));
  let byId = Object.fromEntries((data || []).map((x) => [x.session_id, x]));
  let merged = list.map((s) => {
    let x = byId[s.id] || {};
    return { ...s, tester_code: x.tester_code || "", developer_code: x.developer_code || "", report_key: x.report_key || null };
  });
  return Array.isArray(rows) ? merged : merged[0];
};
// Lets this browser into a session as "tester" or "dev". Resolves true/false; throws on "too many tries".
var joinSession = async (sessionId, role, code) => {
  let { data, error } = await supabase.rpc("join_session", { sid: sessionId, as_role: role, code: code || null });
  if (error) throw new Error(error.message || "Couldn’t check the code. Try again.");
  return data === true;
};
// Roles this browser already has in a session, e.g. ["tester"] or ["admin"].
var myAccess = async (sessionId) => {
  let { data } = await supabase.rpc("my_access", { sid: sessionId });
  return Array.isArray(data) ? data : [];
};
// What a sign-in screen may show before any code: name, people lists, whether codes are on.
var loadSessionEntry = async (sessionId) => {
  let { data, error } = await supabase.rpc("session_entry", { sid: sessionId });
  if (error) throw error;
  return data || null;
};
var STATUS_OPTIONS = [
  {
    value: "Not Tested",
    color: "bg-gray-700 text-gray-300 border-gray-600",
    dot: "bg-gray-500",
    icon: Clock,
  },
  {
    value: "Pass",
    color: "bg-green-900/40 text-green-300 border-green-700",
    dot: "bg-green-500",
    icon: CircleCheck,
  },
  {
    value: "Fail",
    color: "bg-red-900/40 text-red-300 border-red-700",
    dot: "bg-red-500",
    icon: CircleX,
  },
  {
    value: "Blocked",
    color: "bg-orange-900/40 text-orange-300 border-orange-700",
    dot: "bg-orange-500",
    icon: CircleAlert,
  },
  {
    value: "Needs Review",
    color: "bg-yellow-900/40 text-yellow-300 border-yellow-700",
    dot: "bg-yellow-500",
    icon: CircleHelp,
  },
];
var getStatusConfig = (e) => STATUS_OPTIONS.find((t) => t.value === e) || STATUS_OPTIONS[0];
var SURFACE_DARK = "rgb(20 24 35)";
var STORAGE_LIMIT_BYTES = 5242880;
var STORAGE_WARN_AT = 0.8;
var makeFinding = (e = {}) => ({
  status: "Not Tested",
  testedBy: "",
  notes: "",
  bugSeverity: "",
  otherObservations: "",
  screenshots: [],
  recordings: [],
  stepNotes: {},
  stepChecks: {},
  stepNoteOpen: {},
  ...e,
});
var isEmptyValue = (e) => {
  if (e == null) {
    return true;
  }
  let t = String(e).trim();
  return t === "" || t === "—" || t === "nan" || t === "NaN";
};
var parseTesterMap = (e) => {
  if (!e) {
    return {};
  }
  let t = e.match(/\[([^\]]+)\]/);
  if (!t) {
    return {};
  }
  let a = {};
  t[1].split(",").forEach((r) => {
    let o = r.trim().match(/^(\S+)\s*-\s*(.+)$/);
    if (o) {
      a[o[1].trim()] = o[2].trim();
    }
  });
  return a;
};
var isFailureStatus = (e) => {
  if (!e) {
    return false;
  }
  let t = String(e).trim().toLowerCase();
  return t === "fail" || t === "blocked" || t === "fail/blocked" || t === "fail/ blocked";
};
// Anything a developer may need to look at: failed, blocked, or "works but needs review".
var isIssueStatus = (e) => isFailureStatus(e) || String(e || "").trim().toLowerCase() === "needs review";
var stepsToText = (e) =>
  (e || []).map((t, a) => `${a + 1}. ${t}`).join(`
`);
var prettyArrows = (e) => (typeof e == "string" && e.indexOf("->") !== -1 ? e.replace(/->/g, "→") : e);
var timeAgo = (e) => {
  if (!e) {
    return "";
  }
  let t = Date.now() - new Date(e).getTime();
  if (t < 0) {
    return "just now";
  }
  let a = Math.floor(t / 1000);
  if (a < 45) {
    return "just now";
  }
  let r = Math.floor(a / 60);
  if (r < 60) {
    return `${r}m ago`;
  }
  let o = Math.floor(r / 60);
  if (o < 24) {
    return `${o}h ago`;
  }
  let s = Math.floor(o / 24);
  if (s < 30) {
    return `${s}d ago`;
  } else {
    return new Date(e).toLocaleDateString();
  }
};
var parseRecordingUrl = (e) => {
  let t = String(e || "").trim();
  if (!t) {
    return null;
  }
  let a = t.match(/loom\.com\/(?:share|embed)\/([a-zA-Z0-9]+)/);
  if (a) {
    return {
      host: "loom",
      label: "Loom",
      embed: `https://www.loom.com/embed/${a[1]}`,
    };
  }
  a = t.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/);
  if (a) {
    return {
      host: "drive",
      label: "Google Drive",
      embed: `https://drive.google.com/file/d/${a[1]}/preview`,
    };
  }
  a = t.match(/drive\.google\.com\/open\?id=([a-zA-Z0-9_-]+)/);
  if (a) {
    return {
      host: "drive",
      label: "Google Drive",
      embed: `https://drive.google.com/file/d/${a[1]}/preview`,
    };
  }
  a = t.match(/(?:youtube\.com\/watch\?(?:[^&]*&)*v=|youtube\.com\/embed\/)([a-zA-Z0-9_-]{6,})/);
  if (a) {
    return {
      host: "youtube",
      label: "YouTube",
      embed: `https://www.youtube.com/embed/${a[1]}`,
    };
  }
  a = t.match(/youtu\.be\/([a-zA-Z0-9_-]{6,})/);
  if (a) {
    return {
      host: "youtube",
      label: "YouTube",
      embed: `https://www.youtube.com/embed/${a[1]}`,
    };
  }
  a = t.match(/vimeo\.com\/(?:video\/)?(\d+)/);
  if (a) {
    return {
      host: "vimeo",
      label: "Vimeo",
      embed: `https://player.vimeo.com/video/${a[1]}`,
    };
  }
  if (/\.(mp4|webm|mov|m4v|ogg)(\?|#|$)/i.test(t)) {
    return {
      host: "file",
      label: "Video file",
      embed: null,
      isVideoFile: true,
    };
  }
  try {
    return {
      host: "link",
      label: new URL(t).hostname.replace(/^www\./, ""),
      embed: null,
    };
  } catch {
    return {
      host: "link",
      label: "Link",
      embed: null,
    };
  }
};
var CSV_GENERATION_PROMPT =
  'You are generating a User Acceptance Testing (UAT) plan as a CSV file. The CSV will be reviewed by non-technical stakeholders (product owners, QA, business users) and executed manually by testers. Follow the rules below exactly. Consistency across UAT sheets matters more than cleverness, these conventions exist so any tester on any team can pick up the sheet and execute it without translation.\n\n## OUTPUT FORMAT\n\nOutput ONE CSV file and nothing else, no preamble, no explanation, no markdown fences. The first row is the header, exactly:\n\nID,Module,Feature,Title,Tester [1- <Name1>, 2- <Name2>, 3- <Name3>],Pre-conditions,Test Data,Steps,Expected Result,Downstream Check,Edge Case,Pass/Fail,Tester Notes,Bug Severity (P0/ P1 / P2),Other Observations\n\nSubstitute the real tester names supplied in APP CONTEXT into the Tester column header. If no testers are supplied, leave the placeholders.\n\nEvery subsequent row is one test case. CSV rules:\n- Comma-separated. Quote any field that contains a comma, newline, or double quote.\n- Inside quoted fields, escape double quotes by doubling them (`""`).\n- Newlines inside Steps / Test Data / Expected Result / Pre-conditions cells are real newline characters inside the quoted field. Multi-line cells are normal, Steps almost always spans multiple lines.\n- Leave Pass/Fail, Tester Notes, Bug Severity, and Other Observations EMPTY. Tester gets the assigned tester\'s NUMBER (1, 2, 3...), author-assigned, not filled in by the tester. These are reviewed and updated by testers during execution.\n- For optional columns where no value applies, write `—` (em-dash) rather than leaving completely empty, keeps cell counts consistent for spreadsheet review.\n\n## COLUMN DEFINITIONS\n\n**ID**: `<phase-code>-<area-code><nn>` format. Phase code identifies the testing phase or release (`T1`, `T2`, `T3` for sequenced UAT cycles, or `R4` for a release). Area code is a **1–3 letter** shortcode for the feature area, examples seen in real sheets: `L` (Leads), `Q` (Quotes), `P` (Projects), `PO` (Purchase Orders), `ME` (Multi-entity), `AB` (mAIson Bot), `PCH` (Portal Config Homeowner). `nn` is a two-digit sequence within that area, starting at `01`. Examples: `T1-L03`, `T2-PO07`, `T3-PCH02`. Sequence within an area; do not reset across modules. Use the same phase code for an entire test cycle. Same letter may mean different things in different phases, that\'s fine, area codes are scoped to phase.\n\n**Module**: A high-level feature/epic name, usually a single word in Title Case (`Finance`, `Projects`, `Customization`, `Leads`, `Quotes`, `Homeowner`, `Notifications`, `Integration`, `Tools`). Hyphenated compounds are fine (`Multi-entity`), as is product-native capitalization (`mAIson Bot`, `Portal Config`). Group related tests under the same Module value across consecutive rows; do not skip back and forth. A typical UAT sheet has 10–20 modules.\n\n**Feature**: A sub-area inside the Module, sentence case. Mix of styles is fine and reflects what testers will see:\n- Imperative verb phrase: `Create ticket`, `Edit line item`, `Approve invoice`, `Reject with comment`\n- Noun phrase naming a UI surface or workflow: `Status lifecycle`, `Bell drawer`, `Settings page`, `Activity tab`, `AR Aging`\n- UI variant in parens to disambiguate two paths to the same thing: `Create lead (drawer)` vs `Create lead (page)`\n- Colon for sub-action or function call: `Tool call: overdue tasks`, `Write tool: create_lead`\n- Named product component: `EntityPicker reports`, `Composer milestone`, `Gantt drag-resize`\nUse `—` when the test spans the whole module or isn\'t scoped to a single sub-feature (e.g. an end-to-end integration test).\n\n**Title**: A one-line description (no period at the end) that names WHAT is being verified, not how. Be specific and dense:\n- Good: `Create escalation via /escalations/new`\n- Good: `Move escalation through statuses`\n- Good: `Record commission payout`\n- Bad: `Test that creating an escalation works` (verbose, says "test that")\n- Use `→` for sequence, `+` to join multiple verified things in one test, a comma to attach a qualifier or scope.\n\n**Tester [1- <Name1>, 2- <Name2>, ...]**: The header lists each tester\'s number→name mapping. Each row\'s cell contains just the NUMBER (`1`, `2`, `3`) of the assigned tester. Distribute load roughly evenly across testers, but cluster related cases (same Module/Feature) under the same tester so they keep context.\n\n**Pre-conditions**: Compact. Name accounts/data/feature flags needed. Examples:\n- `On /escalations page`\n- `Ticket from E01 exists`\n- `Admin account. Commission entry accrued.`\n- `Feature flag "new_checkout" enabled.`\nUse `—` if no setup is required beyond a logged-in user.\n\n**Test Data**: Concrete sample inputs the tester should use. Multi-line if multiple fields. Examples:\n- `Subject: T1 - Test escalation\\nPriority: Medium\\nCategory: Timeline`\n- `Amount: $500\\nDate: today\\nReference: TEST-001`\nUse `—` if the test doesn\'t require seeded data.\n\n**Steps**: A numbered list, one step per line, beginning each line with `<n>. ` (digit, period, space). Style rules:\n- Imperative voice: `Click`, `Open`, `Navigate to`, `Confirm`. Never `You should click`.\n- Concrete UI paths: `/escalations → \'New Ticket\'`, `Settings → Team → "Invite"`.\n- Quote literal UI text in single quotes inside steps (which avoid the need to double-escape inside the CSV).\n- Inline edge-case probes count as steps: `Try to save without required fields. Confirm BLOCKED with field-level errors.`\n\n**Expected Result**: Prose, not a list. Describe the observable outcome in 1–3 sentences. Style rules:\n- Lead with the success state, then qualifying detail.\n- Mention IDs/formats that should appear: `Ticket created. Auto-generated ticket_id (T-YYYY-NNNNNN). Toast confirms.`\n- Quote literal UI strings the tester should see (banner copy, button text, toast text, error messages).\n- Use SHOUTY caps sparingly for invariants: `BLOCKED`, `ALWAYS`, `regardless of toggle`.\n\n**Downstream Check**: What to verify outside the immediate flow once the action succeeds. Examples: a DB column, an audit log entry, an email sent, a downstream system updated, an ID format conformance. Use `—` if there\'s nothing to verify downstream.\n\n**Edge Case**: Specific edge cases or boundary conditions worth probing in this test. Short note, not a step. Examples: `empty cart`, `max length input`, `cleared on reopen`. Use `—` if no edge case applies.\n\n**Pass/Fail, Tester Notes, Bug Severity (P0/ P1 / P2), Other Observations**: Always blank in the authored CSV. Testers fill these in during execution.\n\nReference (for the AUTHOR\'s awareness only, do not pre-fill these):\n- **Pass/Fail** values testers use in practice: `Pass`, `Fail`, `Blocked`, `Fail/ Blocked` (when a failure also blocks downstream tests), `Partial Pass` (some sub-checks pass), or empty (untested). Authors leave it empty.\n- **Bug Severity** values: `P0` (critical / blocker / data corruption), `P1` (major functional break), `P2` (minor / cosmetic). Only filled when status is `Fail` or `Blocked`, and even then frequently left empty, only ~1% of rows tend to carry a severity in observed sheets.\n- **Tester Notes** captures the main observation when something fails or behaves unexpectedly.\n- **Other Observations** is for side-channel notes the tester wants to flag, UX issues, performance hiccups, unrelated bugs spotted during testing.\n\n## CONTENT RULES\n\n1. **One test = one verifiable behavior.** If you\'re tempted to write `and also verify X` for an unrelated check, that\'s a second test case. Combining is allowed when checks share setup and flow.\n\n2. **Cover the negative path.** When a feature has a guard (refusal, disabled button, hidden control, validation error), add a step that probes it and an Expected Result that names the guard.\n\n3. **Cover the toggle/branch matrix.** When a feature has variants (ON/OFF, role-gated, default/non-default), write steps for each within the same test if they share setup, otherwise as adjacent tests.\n\n4. **Cross-surface verification when relevant.** For features touching multiple surfaces (in-app + email + public page + API), list each surface as a step and require Expected Result to confirm consistency.\n\n5. **Reference ticket/spec codes inline** when the test maps to a known spec item, in the Title or as a Steps prefix.\n\n6. **Sequence tests logically.** Setup tests come before tests that depend on them. Use Pre-conditions to make dependencies explicit (`Ticket from E01 exists`).\n\n## TONE\n\nTerse, technical, no fluff. Read like an engineer wrote it for another engineer to execute. No "please", no "make sure to", no marketing adjectives. UI strings get quotes; everything else is bare.\n\n## WHAT YOU WILL RECEIVE\n\nBelow this prompt the requester will paste two sections:\n\n**APP CONTEXT**: info about the product so you can ground the tests:\n- What the app does (one paragraph)\n- Tester names and their number assignment for the Tester column header (e.g. "Testers: 1-Ruchit, 2-Oliva, 3-Dane")\n- Any standing concepts (multi-tenant? feature flags? environments?) that recur across tests\n- Module/Feature label conventions if continuing an existing sheet (e.g. "use Module=Finance, starting T2-C04")\n\n**FEATURE SCOPE**: what to generate tests for. Any of these work:\n- A feature spec / PRD section\n- A list of tickets or PRs with brief descriptions\n- A bullet list of changes shipped\n- Release notes / changelog entries\n- A raw `git diff`, PR diff, or commit-range summary\n- Source code of changed files\n- A mix of the above\n\nWhen given code or a diff, treat it as the source of truth for behavior. Read what changed, infer the user-visible outcome, and write tests for the outcome, not for the code structure.\n\nYour job: derive Module + Feature labels, enumerate test cases that fully cover the behavior (happy path + negative paths + toggle branches + cross-surface consistency), assign each to a tester by number, and output the CSV.\n\nIf APP CONTEXT is missing details:\n- Default Pre-conditions to the minimum realistic setup, never write `N/A` or `None`. Use `—` only when truly nothing is required.\n- Default Test Data to `—` when the test action doesn\'t need seeded inputs.\n- Pick sensible Module/Feature labels from the feature scope wording.\n- Distribute testers round-robin if no assignment guidance is given.\n\nDo not invent features the input doesn\'t describe, but DO add the standard guard/negative-path checks any responsible UAT plan would include for the described feature.\n\nAfter the CSV, output nothing.\n\n---\n\n# APP CONTEXT (paste below)\n\n<one-paragraph app description>\n<list of personas / test accounts>\n<recurring concepts: multi-tenant, feature flags, environments>\n<starting TC number and module label conventions, if continuing an existing sheet>\n\n# FEATURE SCOPE (paste below)\n\n<paste ANY of: spec / tickets / PR notes / release notes / git diff / PR diff / source code of changed files>';
// Matches app paths like /quotes/<id>/preview or /tools/x?leadId=<lead id>.
// Placeholders in angle brackets may contain spaces (e.g. <lead id>) and stay inside the chip.
var PATH_TOKEN_RE =
  /(?<![a-zA-Z0-9_\/:.])\/[a-zA-Z][a-zA-Z0-9_-]*(?:\/(?:[a-zA-Z0-9_.-]|<[a-zA-Z0-9_][a-zA-Z0-9_ .-]{0,38}>)+)*\/?(?:\?(?:[a-zA-Z0-9_=&.%\-]|<[a-zA-Z0-9_][a-zA-Z0-9_ .-]{0,38}>)+)?/g;
var BaseUrlContext = createContext("");
function PathChipText({ text: e }) {
  let t = useContext(BaseUrlContext);
  let a = t ? t.replace(/\/+$/, "") : "";
  let r = a ? `${a}${e}` : e;
  let o = !!a;
  let [s, l] = useState(false);
  let i = async (u) => {
    u.stopPropagation();
    u.preventDefault();
    try {
      await navigator.clipboard.writeText(e);
      l(true);
      setTimeout(() => l(false), 1200);
    } catch (d) {
      console.warn("Copy to clipboard failed:", d);
    }
  };
  if (o) {
    return (
      <a
        href={r}
        target="_blank"
        rel="noopener noreferrer"
        onClick={(u) => {
          u.stopPropagation();
          // Desktop portals also show the page in the phone-sized preview panel (the new tab still opens).
          window.dispatchEvent(new CustomEvent("uat-preview", { detail: { url: r } }));
        }}
        title={`Open in new tab: ${r}`}
        className="inline-flex items-center gap-1 font-mono text-[12px] border rounded-sm px-1 py-[1px] cursor-pointer transition-colors align-baseline break-all no-underline bg-chip-400/10 text-chip-300 border-chip-400/40 hover:bg-chip-400/20 hover:border-chip-400 hover:text-chip-200"
      >
        <span className="hover:underline underline-offset-2 decoration-chip-400/60">{e}</span>
        <ExternalLink className="w-2.5 h-2.5 flex-shrink-0 opacity-60" />
      </a>
    );
  } else {
    return (
      <code
        role="button"
        tabIndex={0}
        onClick={i}
        onKeyDown={(u) => {
          if (u.key === "Enter" || u.key === " ") {
            u.preventDefault();
            i(u);
          }
        }}
        title={s ? "Copied" : `Click to copy: ${e}`}
        className={`inline-flex items-center gap-1 font-mono text-[12px] border rounded-sm px-1 py-[1px] cursor-pointer transition-colors align-baseline break-all select-none ${s ? "bg-green-500/15 text-green-300 border-green-500/50" : "bg-chip-400/10 text-chip-300 border-chip-400/40 hover:bg-chip-400/20 hover:border-chip-400 hover:text-chip-200"}`}
      >
        <span>{e}</span>
        {s ? (
          <Check className="w-3 h-3 flex-shrink-0" />
        ) : (
          <Copy className="w-2.5 h-2.5 flex-shrink-0 opacity-50" />
        )}
      </code>
    );
  }
}
// ---------------------------------------------------------------------------
// Pings: typing "@Name" in any note notifies that tester or developer (bell in the bottom-right group).
// ---------------------------------------------------------------------------
var PING_SETUP_SQL = `create table if not exists pings (
  id uuid primary key default gen_random_uuid(),
  session_id uuid not null references sessions(id) on delete cascade,
  test_case_id uuid not null references test_cases(id) on delete cascade,
  to_name text not null,
  from_name text not null,
  from_role text,
  tester_tab text,
  field text,
  snippet text,
  created_at timestamptz not null default now(),
  read_at timestamptz
);
create index if not exists idx_pings_to on pings(session_id, to_name, created_at desc);
-- Same as the app's other tables: no row level security (access is gated by the session codes).
alter table pings disable row level security;
grant select, insert, update on pings to anon, authenticated;
do $$ begin
  if not exists (select 1 from pg_publication_tables where pubname = 'supabase_realtime' and tablename = 'pings') then
    alter publication supabase_realtime add table pings;
  end if;
end $$;`;
var isPingSetupError = (e) => {
  let t = String(e?.message || e || "");
  return (/pings/i.test(t) && /exist|relation|schema cache|find the table/i.test(t)) || /row-level security|permission denied/i.test(t);
};
// Profile emojis: everyone's picks for this session ("tester:name" / "dev:name" keys), live.
// Before the profile_emojis table exists, `missing` is true and everyone just gets their default.
var ProfileEmojiContext = createContext({ picks: {}, ready: false, missing: false, save: async () => false });
var isProfileEmojiSetupError = (e) => {
  let t = String(e?.message || e || "");
  return e?.code === "42P01" || e?.code === "PGRST205" || (/profile_emojis/i.test(t) && /exist|relation|schema cache|find the table/i.test(t));
};
function useProfileEmojis(sessionId) {
  let [picks, setPicks] = useState({});
  let [ready, setReady] = useState(false);
  let [missing, setMissing] = useState(false);
  let put = (row) => setPicks((r) => ({ ...r, [pickKey(row.role, row.name_key)]: row.emoji }));
  useEffect(() => {
    if (!sessionId) return;
    let dead = false;
    setPicks({});
    setReady(false);
    (async () => {
      let { data, error } = await supabase.from("profile_emojis").select("role, name_key, emoji").eq("session_id", sessionId);
      if (dead) return;
      if (error) {
        if (isProfileEmojiSetupError(error)) setMissing(true);
        setReady(true);
        return;
      }
      let m = {};
      (data || []).forEach((row) => (m[pickKey(row.role, row.name_key)] = row.emoji));
      setPicks(m);
      setMissing(false);
      setReady(true);
    })();
    let ch = supabase
      .channel(`profile-emojis-${sessionId}-${Math.random().toString(36).slice(2)}`)
      .on("postgres_changes", { event: "*", schema: "public", table: "profile_emojis", filter: `session_id=eq.${sessionId}` }, (pl) => {
        if (pl.new && pl.new.emoji) put(pl.new);
      })
      .subscribe();
    return () => {
      dead = true;
      supabase.removeChannel(ch);
    };
  }, [sessionId]);
  let save = async (role, name, emoji) => {
    let key = nameKey(name);
    if (!sessionId || !key || missing) return false;
    let before = picks[pickKey(role, key)];
    put({ role, name_key: key, emoji });
    let { error } = await supabase
      .from("profile_emojis")
      .upsert({ session_id: sessionId, role, name_key: key, emoji, updated_at: new Date().toISOString() }, { onConflict: "session_id,role,name_key" });
    if (error) {
      setPicks((r) => {
        let n = { ...r };
        if (before) n[pickKey(role, key)] = before;
        else delete n[pickKey(role, key)];
        return n;
      });
      if (isProfileEmojiSetupError(error)) setMissing(true);
      return false;
    }
    return true;
  };
  return { picks, ready, missing, save };
}
// An emoji in a soft tinted circle, beside a person's name. role "dev" gets the developer tint.
function Avatar({ name, role = null, size = 20 }) {
  let { picks } = useContext(ProfileEmojiContext);
  return (
    <span
      aria-hidden="true"
      className={`inline-flex items-center justify-center rounded-full flex-shrink-0 leading-none select-none ${role === "dev" ? "bg-dev-500/15" : "bg-gray-800"}`}
      style={{ width: size, height: size, fontSize: Math.round(size * 0.6) }}
    >
      {emojiFor(picks, name, role)}
    </span>
  );
}
// Options: pick your own profile emoji (saves straight away). The button opens a grid of all emojis.
function ProfileEmojiSetting({ myName, myRole }) {
  let { picks, missing, save } = useContext(ProfileEmojiContext);
  let current = emojiFor(picks, myName, myRole);
  let [failed, setFailed] = useState(false);
  let [open, setOpen] = useState(false);
  let wrap = useRef(null);
  useEffect(() => {
    if (!open) return;
    let away = (ev) => {
      if (wrap.current && !wrap.current.contains(ev.target)) setOpen(false);
    };
    document.addEventListener("mousedown", away);
    return () => document.removeEventListener("mousedown", away);
  }, [open]);
  let pick = async (emoji) => {
    setOpen(false);
    setFailed(false);
    let ok = await save(myRole, myName, emoji);
    if (!ok) setFailed(true);
  };
  return (
    <div>
      <div className="text-[11px] text-gray-400 font-semibold mb-1.5">Profile emoji</div>
      <div className="flex items-center gap-2">
        <div
          ref={wrap}
          className="relative"
          onKeyDown={(ev) => {
            if (ev.key === "Escape" && open) {
              ev.stopPropagation();
              setOpen(false);
            }
          }}
        >
          <button
            type="button"
            disabled={missing}
            onClick={() => setOpen((v) => !v)}
            aria-haspopup="true"
            aria-expanded={open}
            aria-label="Change your emoji"
            className="flex items-center gap-1 pl-1 pr-1.5 py-1 rounded-sm border border-gray-700 hover:bg-gray-800 disabled:opacity-40 disabled:pointer-events-none"
          >
            <Avatar name={myName} role={myRole} size={28} />
            <ChevronDown className="w-4 h-4 text-gray-400" />
          </button>
          {open && (
            <div className="absolute left-0 top-full mt-1 z-10 w-[19rem] p-1.5 bg-gray-900 border border-gray-700 rounded-sm shadow-2xl grid grid-cols-10 gap-0.5">
              {ALL_EMOJIS.map((em) => (
                <button
                  key={em}
                  type="button"
                  onClick={() => pick(em)}
                  aria-label={`Use ${em}`}
                  aria-pressed={em === current}
                  className={`h-7 rounded-sm text-base leading-none hover:bg-gray-800 ${em === current ? "ring-1 ring-gray-400 bg-gray-800" : ""}`}
                >
                  {em}
                </button>
              ))}
            </div>
          )}
        </div>
        <button
          type="button"
          disabled={missing}
          onClick={() => pick(randomEmoji(current))}
          className="text-xs font-medium px-2.5 py-1.5 rounded-sm border border-gray-700 text-gray-200 hover:bg-gray-800 disabled:opacity-40 disabled:pointer-events-none"
        >
          Surprise me
        </button>
      </div>
      <div className="text-xs text-gray-500 mt-1.5">Shown beside your name in discussions, mentions and pings.</div>
      {missing && <div className="text-xs text-gray-500 mt-1">Saving emojis isn't set up for this session yet.</div>}
      {failed && !missing && <div className="text-xs text-red-300 mt-1">Couldn't save that one. Try again.</div>}
    </div>
  );
}
// Everyone in the session who can be pinged, plus who "I" am.
var PeopleContext = createContext({ names: [], me: "" });
var sessionPeople = (e) => {
  let t = [];
  [...(e?.testers || []), ...(e?.developers || [])].forEach((a) => {
    let r = String(a || "").trim();
    if (r && !t.some((o) => o.toLowerCase() === r.toLowerCase())) t.push(r);
  });
  return t;
};
// A mention only counts once something follows the name (a space, punctuation or a new line),
// so half-typed names like "@Sam" (on the way to "@Samantha") don't ping anyone.
// mentionCount / newlyMentioned live in discussion-logic.js (shared with tests).
var escapeRe = (e) => e.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
var pingSnippet = (e, t) => {
  let a = String(e || "");
  let r = a.toLowerCase().indexOf("@" + t.toLowerCase());
  let o = Math.max(0, r - 50);
  let s = a.slice(o, o + 160).replace(/\s+/g, " ").trim();
  return (o > 0 ? "…" : "") + s + (o + 160 < a.length ? "…" : "");
};
var sendPings = async ({ sessionId: e, testCaseId: t, from: a, fromRole: r, testerTab: o, field: s, oldText: l, newText: i, names: u }) => {
  let d = newlyMentioned(l || "", i || "", u || []).filter((c) => c.toLowerCase() !== String(a || "").toLowerCase());
  if (!d.length || !supabase) return;
  let { error: c } = await supabase.from("pings").insert(
    d.map((p) => ({
      session_id: e,
      test_case_id: t,
      to_name: p,
      from_name: a,
      from_role: r,
      tester_tab: o || null,
      field: s || null,
      snippet: pingSnippet(i, p),
    })),
  );
  if (c) console.error(isPingSetupError(c) ? "Pings need the one-time Supabase setup (see the bell panel)." : "Ping failed:", c);
  // Tell the sender how it went (shown as a small toast by the bell group).
  try {
    window.dispatchEvent(new CustomEvent("uat-ping-sent", { detail: { names: d, ok: !c, setup: !!c && isPingSetupError(c), message: c ? String(c.message || c) : "" } }));
  } catch {}
};
// The note fields of a tester's result that can hold pings, keyed so before/after can be compared.
var findingNoteFields = (e) => {
  let t = { notes: e?.notes || "", other_observations: e?.other_observations || "" };
  Object.entries(e?.step_notes || {}).forEach(([a, r]) => (t[`step_notes.${a}`] = r || ""));
  return t;
};
var noteFieldLabel = (e) => {
  if (e === "notes") return "Tester notes";
  if (e === "other_observations") return "Other observations";
  let t = e.replace("step_notes.", "");
  if (t.startsWith("exp-")) return "Expected result note";
  let a = parseInt(t, 10);
  return isNaN(a) ? "Note" : `Step ${a + 1} note`;
};
function MentionChip({ name: e }) {
  let { me: t } = useContext(PeopleContext);
  let a = t && e.toLowerCase() === t.toLowerCase();
  return (
    <span
      className={`inline-flex items-center align-baseline px-1 py-px text-[0.95em] font-semibold rounded-sm border ${a ? "bg-amber-950/60 text-amber-200 border-amber-700" : "bg-violet-950/60 text-violet-200 border-violet-800"}`}
      title={a ? "You were pinged here" : `Pinged ${e}`}
    >
      @{e}
    </span>
  );
}
// Renders text with known "@Name" mentions as chips (longest names first, so "Sam Lee" beats "Sam").
function MentionText({ text: e }) {
  let { names: t } = useContext(PeopleContext);
  if (!e || !e.includes("@") || !t?.length) return normalizePathOnly(e);
  let a = [...t].sort((u, d) => d.length - u.length);
  let r = new RegExp(`(^|[^\\w@])@(${a.map(escapeRe).join("|")})(?![\\w])`, "gi");
  let o = [];
  let s = 0;
  let l;
  while ((l = r.exec(e)) !== null) {
    let u = l.index + l[1].length;
    if (u > s) o.push(<Fragment key={`m${s}`}>{normalizePathOnly(e.slice(s, u))}</Fragment>);
    let d = a.find((c) => c.toLowerCase() === l[2].toLowerCase()) || l[2];
    o.push(<MentionChip name={d} key={`c${u}`} />);
    s = u + 1 + l[2].length;
  }
  if (s < e.length) o.push(<Fragment key={`m${s}`}>{normalizePathOnly(e.slice(s))}</Fragment>);
  return o;
}
// "[Fig. N]" in notes links to the Nth screenshot of the test (see FigureContext / MentionTextarea).
var FIG_TOKEN_RE = /\[Fig\. (\d+)\]/g;
var FigureContext = createContext(null);
function FigChip({ n: e }) {
  let t = useContext(FigureContext);
  let a = t?.shots?.[e - 1];
  if (!a || !t.open) {
    return `[Fig. ${e}]`;
  }
  return (
    <button
      type="button"
      onClick={(r) => {
        r.preventDefault();
        r.stopPropagation();
        t.open(e - 1);
      }}
      className="inline-flex items-center gap-1 align-baseline mx-0.5 px-1.5 py-px text-[11px] font-mono font-semibold bg-sky-950/60 text-sky-300 border border-sky-800 rounded-sm transition-colors hover:bg-sky-900/60 hover:text-sky-100"
      title={`Open ${a.name || `Fig. ${e}`}`}
    >
      <ImageIcon className="w-3 h-3" />
      Fig. {e}
    </button>
  );
}
// Renumbers "[Fig. N]" references after screenshot number `e` (1-based) is removed.
var renumberFigRefs = (e, t) =>
  typeof e != "string"
    ? e
    : e.replace(FIG_TOKEN_RE, (a, r) => {
        let o = parseInt(r, 10);
        if (o === t) return "[image removed]";
        return o > t ? `[Fig. ${o - 1}]` : a;
      });
// Note shorthand, like Slack: **bold**, _italic_, ~~strikethrough~~. Splits text into { text, b, i, s } pieces
// (they can nest). Underscores inside words (snake_case, /new_lead) are left alone.
var FMT_RULES = [
  { k: "b", re: /\*\*(?=\S)([\s\S]*?\S)\*\*/ },
  { k: "s", re: /~~(?=\S)([\s\S]*?\S)~~/ },
  { k: "i", re: /(^|[^\w])_(?=\S)([^_\n]*?\S)_(?!\w)/ },
];
var hasFmt = (t) => typeof t === "string" && /\*\*|~~|_/.test(t);
var fmtSegments = (text, flags = {}) => {
  let t = String(text ?? "");
  let out = [];
  while (t) {
    let best = null;
    for (let r of FMT_RULES) {
      let m = r.re.exec(t);
      if (!m) continue;
      let start = m.index + (r.k === "i" ? m[1].length : 0);
      if (!best || start < best.start) best = { r, m, start };
    }
    if (!best) {
      out.push({ text: t, ...flags });
      break;
    }
    let { r, m, start } = best;
    if (start > 0) out.push({ text: t.slice(0, start), ...flags });
    out.push(...fmtSegments(r.k === "i" ? m[2] : m[1], { ...flags, [r.k]: true }));
    t = t.slice(m.index + m[0].length);
  }
  return out;
};
// Exports: the same shorthand as HTML (PDF) and as Word text runs.
var exportFmt = (raw) =>
  fmtSegments(raw)
    .map((g) => {
      let h = exportEsc(g.text).replace(/\n/g, "<br>");
      if (g.s) h = `<s>${h}</s>`;
      if (g.i) h = `<i>${h}</i>`;
      if (g.b) h = `<b>${h}</b>`;
      return h;
    })
    .join("");
var docxRuns = (text, p = {}) => {
  let runs = [];
  let first = true;
  fmtSegments(text).forEach((g) =>
    g.text.split("\n").forEach((h, b) => {
      runs.push(
        new TextRun({
          text: h,
          break: b > 0 ? 1 : 0,
          ...p,
          ...(g.b ? { bold: true } : {}),
          ...(g.i ? { italics: true } : {}),
          ...(g.s ? { strike: true } : {}),
        }),
      );
      first = false;
    }),
  );
  return runs;
};
var normalizePath = (e) => {
  if (e == null) {
    return e;
  }
  if (hasFmt(e)) {
    return fmtSegments(e).map((g, k) => {
      let el = normalizePathPlain(g.text);
      if (g.s) el = <s className="opacity-75">{el}</s>;
      if (g.i) el = <em>{el}</em>;
      if (g.b) el = <strong className="font-semibold">{el}</strong>;
      return <Fragment key={`fmt${k}`}>{el}</Fragment>;
    });
  }
  return normalizePathPlain(e);
};
var normalizePathPlain = (e) => {
  if (e == null) {
    return e;
  }
  let t = String(e);
  if (!t.includes("[Fig. ")) {
    return t.includes("@") ? <MentionText text={t} /> : normalizePathOnly(t);
  }
  let a = [];
  let r = 0;
  let o;
  for (FIG_TOKEN_RE.lastIndex = 0; (o = FIG_TOKEN_RE.exec(t)) !== null;) {
    if (o.index > r) {
      a.push(<MentionText text={t.substring(r, o.index)} key={`t${r}`} />);
    }
    a.push(<FigChip n={parseInt(o[1], 10)} key={`f${o.index}`} />);
    r = o.index + o[0].length;
  }
  if (r < t.length) {
    a.push(<MentionText text={t.substring(r)} key={`t${r}`} />);
  }
  return a;
};
// Textarea with two pickers: "#" offers the test's screenshots (e.g. "#fig1" → Fig. 1, inserting "[Fig. N]"),
// and "@" offers the session's testers and developers (inserting "@Name ", which pings them).
function MentionTextarea({ value: e, onChange: t, onKeyDown: a, onBlur: r, showRefs: o = true, allowFigures = true, ...s }) {
  let l = useContext(FigureContext);
  let people = useContext(PeopleContext);
  let i = useRef(null);
  let [u, d] = useState(null);
  let [c, p] = useState(0);
  let h = l?.shots || [];
  let b = (x) => {
    let g = x.selectionStart ?? x.value.length;
    let v = x.value.slice(0, g);
    let k = /(^|\s)([#@])(fig\.?\s?\d{0,3}|[^\s@#]{0,20})$/i.exec(v);
    if (k && k[2] === "#" && !allowFigures) k = null;
    if (k) {
      d({ start: g - k[3].length - 1, end: g, query: k[3], kind: k[2] === "@" ? "people" : "figs" });
    } else {
      d(null);
    }
    p(0);
  };
  let peopleMatches =
    u && u.kind === "people"
      ? (people.names || [])
          .filter((x) => x.toLowerCase() !== String(people.me || "").toLowerCase())
          .filter((x) => {
            let g = u.query.toLowerCase();
            return !g || x.toLowerCase().startsWith(g) || x.toLowerCase().includes(g);
          })
      : [];
  let insertPerson = (x) => {
    if (!u) return;
    let g = `@${x} `;
    let v = (e || "").slice(0, u.start) + g + (e || "").slice(u.end);
    let k = u.start + g.length;
    d(null);
    t({ target: { value: v } });
    requestAnimationFrame(() => {
      let C = i.current;
      if (C) {
        C.focus();
        C.setSelectionRange(k, k);
      }
    });
  };
  let _ = u && u.kind === "figs"
    ? h
        .map((x, g) => ({ idx: g, name: x.name || "" }))
        .filter((x) => {
          let g = u.query.toLowerCase().replace(/[^a-z0-9]/g, "");
          if (!g) return true;
          let v = `fig${x.idx + 1}`;
          return v.startsWith(g) || String(x.idx + 1).startsWith(g) || x.name.toLowerCase().replace(/[^a-z0-9]/g, "").includes(g);
        })
    : [];
  let S = (x) => {
    if (!u) return;
    let g = `[Fig. ${x + 1}] `;
    let v = (e || "").slice(0, u.start) + g + (e || "").slice(u.end);
    let k = u.start + g.length;
    d(null);
    t({ target: { value: v } });
    requestAnimationFrame(() => {
      let C = i.current;
      if (C) {
        C.focus();
        C.setSelectionRange(k, k);
      }
    });
  };
  let I = [];
  if (o && e && e.includes("[Fig. ")) {
    let x;
    for (FIG_TOKEN_RE.lastIndex = 0; (x = FIG_TOKEN_RE.exec(e)) !== null;) {
      let g = parseInt(x[1], 10);
      if (!I.includes(g)) I.push(g);
    }
  }
  return (
    <div className="relative">
      <textarea
        ref={i}
        value={e}
        onChange={(x) => {
          t(x);
          b(x.target);
        }}
        onKeyDown={(x) => {
          if (u) {
            if (x.key === "Escape") {
              x.preventDefault();
              x.stopPropagation();
              d(null);
              return;
            }
            if (u.kind === "people" && peopleMatches.length > 0) {
              if (x.key === "ArrowDown") {
                x.preventDefault();
                p((g) => (g + 1) % peopleMatches.length);
                return;
              }
              if (x.key === "ArrowUp") {
                x.preventDefault();
                p((g) => (g - 1 + peopleMatches.length) % peopleMatches.length);
                return;
              }
              if (x.key === "Enter" || x.key === "Tab") {
                x.preventDefault();
                insertPerson(peopleMatches[Math.min(c, peopleMatches.length - 1)]);
                return;
              }
            }
            if (_.length > 0) {
              if (x.key === "ArrowDown") {
                x.preventDefault();
                p((g) => (g + 1) % _.length);
                return;
              }
              if (x.key === "ArrowUp") {
                x.preventDefault();
                p((g) => (g - 1 + _.length) % _.length);
                return;
              }
              if (x.key === "Enter" || x.key === "Tab") {
                x.preventDefault();
                S(_[Math.min(c, _.length - 1)].idx);
                return;
              }
            }
          }
          a?.(x);
        }}
        onClick={(x) => b(x.target)}
        onBlur={(x) => {
          setTimeout(() => d(null), 120);
          r?.(x);
        }}
        {...s}
      />
      {u && u.kind === "people" && (
        <div className="absolute left-0 right-0 top-full mt-1 z-30 bg-gray-900 border border-gray-700 rounded-sm shadow-2xl overflow-hidden">
          {peopleMatches.length === 0 ? (
            <div className="px-3 py-2 text-xs text-gray-400">
              {(people.names || []).length > 1 ? `No one matches "${u.query}".` : "No one else is in this session yet."}
            </div>
          ) : (
            <div className="max-h-56 overflow-y-auto py-1">
              {peopleMatches.map((x, g) => (
                <button
                  type="button"
                  key={x}
                  onMouseDown={(v) => {
                    v.preventDefault();
                    insertPerson(x);
                  }}
                  onMouseEnter={() => p(g)}
                  className={`w-full flex items-center gap-2.5 px-2.5 py-1.5 text-left text-xs ${g === c ? "bg-gray-800 text-gray-100" : "text-gray-300"}`}
                >
                  <Avatar name={x} size={20} />
                  <span className="truncate">{x}</span>
                </button>
              ))}
            </div>
          )}
          <div className="px-2.5 py-1 border-t border-gray-800 text-[10px] text-gray-500">
            ↑↓ to choose · Enter to ping · Esc to close
          </div>
        </div>
      )}
      {u && u.kind === "figs" && (
        <div className="absolute left-0 right-0 top-full mt-1 z-30 bg-gray-900 border border-gray-700 rounded-sm shadow-2xl overflow-hidden">
          {h.length === 0 ? (
            <div className="px-3 py-2 text-xs text-gray-400">
              No screenshots on this test yet. Upload one under Screenshots, then type # to link it.
            </div>
          ) : _.length === 0 ? (
            <div className="px-3 py-2 text-xs text-gray-400">No screenshot matches "{u.query}".</div>
          ) : (
            <div className="max-h-56 overflow-y-auto py-1">
              {_.map((x, g) => (
                <button
                  type="button"
                  key={x.idx}
                  onMouseDown={(v) => {
                    v.preventDefault();
                    S(x.idx);
                  }}
                  onMouseEnter={() => p(g)}
                  className={`w-full flex items-center gap-2.5 px-2.5 py-1.5 text-left text-xs ${g === c ? "bg-gray-800 text-gray-100" : "text-gray-300"}`}
                >
                  <img
                    src={h[x.idx].url}
                    alt=""
                    className="w-10 h-7 object-cover rounded-sm border border-gray-700 flex-shrink-0 bg-gray-950"
                  />
                  <span className="font-mono font-semibold text-sky-300 flex-shrink-0">Fig. {x.idx + 1}</span>
                  <span className="truncate text-gray-500">{x.name}</span>
                </button>
              ))}
            </div>
          )}
          <div className="px-2.5 py-1 border-t border-gray-800 text-[10px] text-gray-500">
            ↑↓ to choose · Enter to insert · Esc to close
          </div>
        </div>
      )}
      {I.length > 0 && (
        <div className="flex flex-wrap items-center gap-1 mt-1">
          <span className="text-[10px] text-gray-500">Linked:</span>
          {I.map((x) => (
            <FigChip n={x} key={x} />
          ))}
        </div>
      )}
    </div>
  );
}
// Full web addresses (https://…) are shown as one plain link, never split into path chips.
var FULL_URL_RE = /\bhttps?:\/\/[^\s<>"'`]+/g;
var normalizePathOnly = (e) => {
  if (e == null) {
    return e;
  }
  let t = String(e);
  if (!t.includes("/")) {
    return t;
  }
  if (/https?:\/\//i.test(t)) {
    let a = [];
    let r = 0;
    let o;
    for (FULL_URL_RE.lastIndex = 0; (o = FULL_URL_RE.exec(t)) !== null;) {
      let l = o[0].replace(/[.,;:!?)\]]+$/, "");
      if (o.index > r) {
        a.push(<Fragment key={`s${r}`}>{normalizePathOnlyPlain(t.substring(r, o.index))}</Fragment>);
      }
      a.push(
        <a
          key={`u${o.index}`}
          href={l}
          target="_blank"
          rel="noopener noreferrer"
          onClick={(i) => i.stopPropagation()}
          className="text-sky-300 underline decoration-sky-700 underline-offset-2 break-all hover:text-sky-200"
        >
          {l}
        </a>,
      );
      r = o.index + l.length;
      FULL_URL_RE.lastIndex = r;
    }
    if (r < t.length) {
      a.push(<Fragment key={`s${r}`}>{normalizePathOnlyPlain(t.substring(r))}</Fragment>);
    }
    return a;
  }
  return normalizePathOnlyPlain(t);
};
var normalizePathOnlyPlain = (e) => {
  let t = String(e);
  if (!t.includes("/")) {
    return t;
  }
  let a = [];
  let r = 0;
  let o;
  for (PATH_TOKEN_RE.lastIndex = 0; (o = PATH_TOKEN_RE.exec(t)) !== null;) {
    if (o.index > r) {
      a.push(t.substring(r, o.index));
    }
    a.push(<PathChipText text={o[0]} key={`p${o.index}`} />);
    r = o.index + o[0].length;
  }
  if (r === 0) {
    return t;
  } else {
    if (r < t.length) {
      a.push(t.substring(r));
    }
    return a;
  }
};
var parseSteps = (e) => {
  if (!e || typeof e != "string") {
    return [];
  }
  let t = e.trim();
  if (!t) {
    return [];
  }
  let a = /^\s*(?:\(?\d+[\.\)\:]|step\s+\d+[\.\)\:]?|[-*•])\s+/i;
  let r = (i) => i.replace(a, "").trim();
  let o = t
    .split(/\n+/)
    .map((i) => i.trim())
    .filter((i) => i.length > 0);
  if (o.length === 0) {
    return [];
  }
  if (!o.some((i) => a.test(i))) {
    return o;
  }
  let l = [];
  for (let i of o) {
    if (a.test(i)) {
      l.push(r(i));
    } else if (l.length > 0) {
      l[l.length - 1] += `
${i}`;
    } else {
      l.push(i);
    }
  }
  return l.filter((i) => i.length > 0);
};
// ---------------------------------------------------------------------------
// Test case import: CSV files and multi-tab spreadsheets (.xlsx).
// Column headers are matched loosely, so "Test" works as "Title",
// "Preconditions" as "Pre-conditions", "Expected result" as "Expected Result", etc.
// ---------------------------------------------------------------------------
var normalizeHeader = (e) => String(e ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");
var HEADER_ALIASES = {
  testId: ["id", "testid", "testcaseid", "tcid", "caseid", "testno", "no", "step", "stepno", "stepid"],
  module: ["module", "epic"],
  feature: ["feature", "featurearea", "subfeature", "area", "scene"],
  title: ["title", "test", "testcase", "testtitle", "testcasetitle", "testname", "scenario", "testscenario", "trythis"],
  preConditions: ["preconditions", "precondition", "prerequisites", "prerequisite", "setup"],
  testData: ["testdata", "data"],
  steps: ["steps", "teststeps", "stepstoreproduce", "procedure", "how", "howto", "instructions"],
  expectedResult: ["expectedresult", "expectedresults", "expected", "expectedoutcome", "youshouldsee", "shouldsee"],
  downstreamCheck: ["downstreamcheck", "downstreamchecks", "downstream"],
  edgeCase: ["edgecase", "edgecases"],
  devBranchName: ["devbranchname", "devbranch", "branch", "branchname"],
  focus: ["focus", "focusarea", "testfocus", "category", "testtype"],
  priority: ["priority", "prio", "testpriority"],
  // Folded into other fields: "Log in as" → Pre-conditions, "Files to use" → Test Data.
  loginAs: ["loginas", "youare", "persona", "loginuser"],
  filesToUse: ["filestouse", "files", "samplefiles", "filesneeded"],
  // Also folded in (e.g. OpenMaison's round sheets): Device, ⚠ Shared setting and Known issue → Pre-conditions,
  // Case (which checks a test covers) → Test Data.
  device: ["device", "devices"],
  sharedSetting: ["sharedsetting", "sharedsettings", "studiosetting"],
  knownIssue: ["knownissue", "knownissues"],
  covers: ["case", "cases", "covers"],
};
// Cells that mean "nothing here".
var blankCell = (v) => !v || /^(none|no|n\/a|na|—|-|–)$/i.test(String(v).trim());
var resolveColumns = (e) => {
  let t = e.map((r) => String(r ?? "").trim());
  let a = t.map(normalizeHeader);
  let r = {};
  for (let [o, l] of Object.entries(HEADER_ALIASES)) {
    let i = a.findIndex((u) => u && l.includes(u));
    if (i >= 0) {
      r[o] = t[i];
    }
  }
  let o =
    t.find((l) => /^tester\s*\[/i.test(l)) ||
    t.find((l, i) => ["tester", "testers", "assignee", "assignedto", "assignedtester"].includes(a[i]));
  if (o) {
    r.tester = o;
  }
  return r;
};
var fileBaseName = (e) =>
  String(e || "")
    .replace(/\.[a-z0-9]+$/i, "")
    .replace(/[_]/g, " ")
    .trim();
// rows: array of objects keyed by header text, each with __rowNum (sheet/CSV row number)
var rowsToTestCases = (e, t, a) => {
  let r = resolveColumns(t);
  let o = [];
  if (!r.testId) o.push("ID");
  if (!r.title && !r.steps) o.push("Title (or Test) / Steps");
  if (o.length > 0) {
    return {
      error: `Missing required column(s): ${o.join(", ")}.`,
    };
  }
  let l = parseTesterMap(r.tester);
  let i = (d, c) => (r[c] ? String(d[r[c]] ?? "").trim() : "");
  let u = e
    .filter((d) => i(d, "title") || i(d, "steps"))
    .map((d, c) => ({
      position: c,
      rowNum: d.__rowNum,
      testId: a.idPrefix && i(d, "testId") ? `${a.idPrefix} ${i(d, "testId")}` : i(d, "testId"),
      module: i(d, "module") || a.fallbackModule || "",
      feature: i(d, "feature"),
      title: i(d, "title"),
      preConditions: [
        i(d, "loginAs") && `Log in as: ${i(d, "loginAs")}`,
        !blankCell(i(d, "device")) && `Device: ${i(d, "device")}`,
        !blankCell(i(d, "sharedSetting")) && "⚠ Changes a setting the whole studio shares: announce it first, then change it back.",
        i(d, "preConditions"),
        !blankCell(i(d, "knownIssue")) && `Known issue: ${i(d, "knownIssue")}`,
      ]
        .filter(Boolean)
        .join("\n"),
      testData: [
        i(d, "testData"),
        i(d, "filesToUse") && `Files: ${i(d, "filesToUse").replace(/\s*\n\s*/g, ", ")}`,
        !blankCell(i(d, "covers")) && `Covers: ${i(d, "covers")}`,
      ]
        .filter(Boolean)
        .join("\n"),
      // Tester-tab sheets split a step into parts ("A. …", "B. …"): each part heading becomes its own line.
      steps: a.tabTester
        ? parseSteps(i(d, "steps")).flatMap((x) => String(x).split(/\n(?=[A-Z]\.\s)/).map((y) => y.trim()).filter(Boolean))
        : parseSteps(i(d, "steps")),
      expectedResult: i(d, "expectedResult"),
      downstreamCheck: i(d, "downstreamCheck"),
      edgeCase: i(d, "edgeCase"),
      devBranchName: i(d, "devBranchName"),
      focus: i(d, "focus") || d.__chapter || "",
      priority: i(d, "priority"),
      initialTester: (() => {
        let p = i(d, "tester");
        if (!p || p === "—") {
          return a.tabTester || "";
        }
        return l[p] || p;
      })(),
    }));
  if (u.length === 0) {
    return {
      error: "No test case rows found (rows need a Title/Test or Steps value).",
    };
  }
  let d = Object.values(l);
  if (d.length === 0) {
    // No "Tester [1 - Name, ...]" mapping: use names typed directly in the tester column.
    d = Array.from(new Set(u.map((c) => c.initialTester).filter((c) => c && !/^\d+$/.test(c))));
  }
  return {
    testCases: u,
    testers: d,
    testerColHeader: r.tester || "Tester",
  };
};
var parseCsvFile = (e) =>
  new Promise((t) => {
    if (!e) {
      t({
        error: "No file provided.",
      });
      return;
    }
    Papa.parse(e, {
      header: true,
      dynamicTyping: false,
      skipEmptyLines: true,
      transformHeader: (a) => a.trim(),
      complete: (a) => {
        let r = (a.errors || []).filter(
          (p) => p.type === "Quotes" || p.type === "FieldMismatch" || p.code === "UndetectableDelimiter",
        );
        if (r.length > 0) {
          t({
            error: `CSV could not be parsed: ${r[0].message || r[0].code}. Make sure your file is a valid CSV (no markdown fences, no preamble text).`,
          });
          return;
        }
        let o = (a.meta?.fields || []).map((p) => p.trim());
        let l = a.data.map((p, h) => ({
          ...p,
          __rowNum: h + 2,
        }));
        // One CSV per tester ("Tester 2.csv"): its tests go to that tester, like a tester tab in a workbook.
        let tm = fileBaseName(e.name).match(/\btester\s*(\d+)\b/i);
        t(
          rowsToTestCases(l, o, {
            fallbackModule: tm ? "" : fileBaseName(e.name),
            tabTester: tm ? `Tester ${tm[1]}` : "",
            idPrefix: tm ? `T${tm[1]}` : "",
          }),
        );
      },
      error: (a) =>
        t({
          error: `Parse failed: ${a.message || "unknown error"}`,
        }),
    });
  });
// "Read me": instructions shown to testers in a side panel. Stored as light markup in sessions.readme:
//   "# Heading" lines, "Term :: description" lines, plain paragraphs, blank lines between groups.
var README_TAB_NAMES = /(start\s*here|read\s*me|instruction|guide|how\s*to)/i;
var sheetRowsToReadme = (e) => {
  let t = [];
  let a = true;
  e.forEach((r) => {
    let o = (r || []).map((l) => String(l ?? "").replace(/\s+$/g, "").trim()).filter(Boolean);
    if (o.length === 0) {
      if (t.length && t[t.length - 1] !== "") t.push("");
      return;
    }
    if (o.length === 1) {
      let l = o[0].replace(/\n+/g, " ");
      if (a) {
        t.push(`# ${l}`);
      } else if (l.length <= 40 && !/[.!?:,…]$/.test(l)) {
        if (t.length && t[t.length - 1] !== "") t.push("");
        t.push(`## ${l}`);
      } else {
        t.push(l);
      }
    } else {
      t.push(`${o[0].replace(/\n+/g, " ")} :: ${o.slice(1).join(" · ").replace(/\n+/g, " ")}`);
    }
    a = false;
  });
  while (t.length && t[t.length - 1] === "") t.pop();
  return t.join("\n");
};
var README_SETUP_SQL = "alter table sessions add column if not exists readme text;";
var isReadmeSetupError = (e) => /readme/i.test(String(e?.message || e || ""));
// Per-session switches for whether testers / developers must enter an access code. Missing column = code required.
var CODE_TOGGLE_SETUP_SQL =
  "alter table sessions add column if not exists tester_code_required boolean not null default true; alter table sessions add column if not exists developer_code_required boolean not null default true;";
var isCodeToggleSetupError = (e) => /code_required/i.test(String(e?.message || e || ""));
var testerCodeOn = (s) => s?.tester_code_required !== false;
// When every test shares one module (e.g. they all came from a tab called "UAT"), the label adds nothing, so lists hide it.
var sameModuleForAll = (e) => new Set((e || []).map((t) => String(t.module || "").trim().toLowerCase())).size <= 1;
// ---- App name + browser tab title ----
var APP_NAME = "UAT Collaborator";
var SHORT_NAME_SETUP_SQL = "alter table sessions add column if not exists short_name text;";
// The session's Google Sheet, kept so testers and devs can open it from the Focus tests window.
var SHEET_URL_SETUP_SQL = "alter table sessions add column if not exists sheet_url text;";
var isSheetUrlSetupError = (e) => /sheet_url/i.test(String(e?.message || e || ""));
// Saves the sheet link on the session; quietly does nothing if the column isn't set up yet.
var saveSessionSheetUrl = async (sid, url) => {
  if (!supabase || !sid || !url) return;
  let { error } = await supabase.from("sessions").update({ sheet_url: url }).eq("id", sid);
  if (error) console.warn(isSheetUrlSetupError(error) ? `To keep the Google Sheet link, run in Supabase: ${SHEET_URL_SETUP_SQL}` : error);
};
var isShortNameSetupError = (e) => /short_name/i.test(String(e?.message || e || ""));
// Short product name for the tab, e.g. "OpenMaison": the session's Short name, else the first word of its name.
var sessionShortName = (s) => String(s?.short_name || "").trim() || String(s?.name || "").trim().split(/\s+/)[0] || "Session";
// Tab title = "(unread pings) <base>"; the portals set the base, the bell sets the count.
var tabTitle = { base: APP_NAME, count: 0 };
var applyTabTitle = () => {
  if (typeof document === "undefined") return;
  let c = tabTitle.count;
  document.title = (c > 0 ? `(${c > 99 ? "99+" : c}) ` : "") + tabTitle.base;
};
var setTabTitleBase = (b) => {
  tabTitle.base = b || APP_NAME;
  applyTabTitle();
};
var setTabTitleCount = (n) => {
  tabTitle.count = n || 0;
  applyTabTitle();
};
function usePortalTabTitle(session, roleLabel) {
  let sn = sessionShortName(session);
  useEffect(() => {
    setTabTitleBase(`${sn} · ${roleLabel} – ${APP_NAME}`);
    return () => setTabTitleBase(APP_NAME);
  }, [sn, roleLabel]);
}
// Dev "Fixed" has two stages: not merged yet (testers just see a quiet "Fixed – not merged") and
// retest ready (testers get the Review Fix flag). Marks without a stage count as retest ready.
var FIX_STAGE_SETUP_SQL = "alter table done_marks add column if not exists fix_stage text;";
var isFixStageSetupError = (e) => /fix_stage/i.test(String(e?.message || e || ""));
var isNotMerged = (m) => m?.status === "fixed" && m.fix_stage === "not_merged";
var isRetestReady = (m) => m?.status === "fixed" && m.fix_stage !== "not_merged";
var devCodeOn = (s) => s?.developer_code_required !== false;
// Tabs whose names look like instructions, overviews, issue logs or question lists start unticked
// (the admin can still tick them).
var NON_TEST_TAB_NAMES =
  /(start\s*here|summary|overview|read\s*me|instruction|cover|guide|index|dashboard|issue|bug|question|not\s*built|\blog\b|changelog)/i;
// Returns one entry per tab: { name, testCases, testers, testerColHeader } or { name, skipped }
// Rows of a "Missing or other" tab (Date, Who, Type, Module, Where, What happened, Screenshot link, Our reply,
// Status, Re-tested) → other_findings rows. Status and Re-tested map onto the app's own steps.
var parseOtherFindingsRows = (u) => {
  let hi = u.slice(0, 25).findIndex((row) => {
    let n = row.map(normalizeHeader);
    return n.includes("type") && (n.includes("who") || n.some((x) => x.startsWith("whathappened")));
  });
  if (hi < 0) return [];
  let head = u[hi].map(normalizeHeader);
  let col = (...keys) => head.findIndex((h) => keys.some((k) => h === k || h.startsWith(k)));
  let c = {
    date: col("date"),
    who: col("who"),
    type: col("type"),
    module: col("module"),
    where: col("where"),
    what: col("whathappened", "what"),
    shot: col("screenshot"),
    reply: col("ourreply", "reply"),
    status: col("status"),
    retest: col("retested"),
  };
  let v = (row, k) => (c[k] >= 0 ? String(row[c[k]] ?? "").trim() : "");
  let typeOf = (t) => OTHER_TYPES.find((x) => normalizeHeader(x).startsWith(normalizeHeader(t).slice(0, 6))) || t;
  let statusOf = (t) => (/^fixing/i.test(t) ? "in_progress" : /re-?test/i.test(t) ? "ready" : /^fixed/i.test(t) ? "fixed" : null);
  let retestOf = (t) => (/fixed now/i.test(t) ? "fixed_now" : /still/i.test(t) ? "still_wrong" : null);
  return u
    .slice(hi + 1)
    .filter((row) => v(row, "what") || v(row, "where") || v(row, "type"))
    .map((row) => {
      let shot = v(row, "shot");
      let when = Date.parse(v(row, "date"));
      return {
        tester_name: v(row, "who") || "Imported",
        ...(isNaN(when) ? {} : { created_at: new Date(when).toISOString() }),
        type: v(row, "type") ? typeOf(v(row, "type")) : "",
        module: v(row, "module"),
        location: v(row, "where"),
        details: v(row, "what"),
        recordings: /^https?:\/\//i.test(shot) ? [{ url: shot }] : [],
        dev_reply: v(row, "reply"),
        dev_status: statusOf(v(row, "status")),
        retest: retestOf(v(row, "retest")),
      };
    });
};
var parseWorkbookFile = async (e) => {
  let t;
  try {
    let a = await e.arrayBuffer();
    t = XLSX.read(a, {
      type: "array",
    });
  } catch (a) {
    return [
      {
        name: e.name,
        skipped: `Couldn't open this file: ${a.message || "unknown error"}`,
      },
    ];
  }
  let a = t.Workbook?.Sheets || [];
  let out = t.SheetNames.map((r) => {
    let o = t.Sheets[r];
    let l = a.find((h) => h.name === r)?.Hidden;
    if (!o || !o["!ref"]) {
      return {
        name: r,
        skipped: "Empty tab",
      };
    }
    let i = XLSX.utils.decode_range(o["!ref"]).s.r;
    let u = XLSX.utils.sheet_to_json(o, {
      header: 1,
      defval: "",
      raw: false,
      blankrows: true,
    });
    let d = u.slice(0, 25).findIndex((h) => {
      let b = resolveColumns(h);
      return b.testId && (b.title || b.steps);
    });
    // The sheet's "Missing or other" tab: rows become Other findings in the new session.
    if (d < 0 && /missing\s*(or|&|and)\s*other/i.test(r)) {
      return { name: r, skipped: "Other findings", otherFindings: parseOtherFindingsRows(u) };
    }
    if (d < 0) {
      return {
        name: r,
        skipped: "No test table found",
        readmeText: README_TAB_NAMES.test(r.trim()) ? sheetRowsToReadme(u) : undefined,
      };
    }
    let c = u[d].map((h) => String(h ?? "").trim());
    let p = u.slice(d + 1).map((h, b) => {
      let _ = {
        __rowNum: i + d + 2 + b,
      };
      c.forEach((S, I) => {
        if (S && !(S in _)) {
          _[S] = h[I] ?? "";
        }
      });
      return _;
    });
    // Chapter rows (e.g. "Chapter 2 · Leads — Add, find and work leads…") sit between tests: the tests
    // below one get "Ch 2 · Leads" as their Focus area, so the Focus filter works as a chapter filter.
    let chapter = "";
    p.forEach((row) => {
      let first = String(row[c.find((x) => x)] ?? "").trim();
      let m = first.match(/^chapter\s*(\d+)\s*[·:.-]\s*([^—–\n]+)/i);
      if (m) chapter = `Ch ${m[1]} · ${m[2].trim()}`;
      row.__chapter = chapter;
    });
    // A tab per tester ("UAT · Tester 2"): its tests go to "Tester 2", with IDs like "T2 1.01" so the
    // step numbers that restart in every tab stay unique.
    let tm = r.match(/\btester\s*(\d+)\b/i);
    let h = rowsToTestCases(p, c, {
      fallbackModule: r.trim(),
      tabTester: tm ? `Tester ${tm[1]}` : "",
      idPrefix: tm ? `T${tm[1]}` : "",
    });
    if (h.error) {
      return {
        name: r,
        skipped: h.error,
      };
    }
    return {
      name: r,
      ...h,
      hidden: !!l,
      defaultOff: !!l || NON_TEST_TAB_NAMES.test(r.trim()),
    };
  });
  // Sheets with one tab per tester use their own answer legend; add how it maps onto the app's buttons.
  if (out.some((x) => x.testCases?.some((tc) => /^Tester \d+$/.test(tc.initialTester || "")))) {
    let rm = out.find((x) => x.readmeText);
    if (rm) rm.readmeText = rm.readmeText + "\n\n" + TAB_SHEET_ANSWER_GUIDE;
  }
  return out;
};
var TAB_SHEET_ANSWER_GUIDE = [
  "# How to answer in this app",
  "Sign in :: Pick your tab’s slot as your name (Tester 1, Tester 2…). Your tab’s tests are your Suggested list.",
  "✅ Works :: Pass",
  "🟡 Works, but… :: Needs review, and say what in your notes",
  "❌ Doesn’t work :: Fail, and say what you did and what you saw",
  "🔍 Couldn’t find it :: Fail, and say where you looked",
  "⏭️ Skipped :: Blocked, and say why",
  "📌 Known issue :: Needs review, and write “Known issue” in your notes",
  "Re-tested :: When a fix shows as ready to retest, try again and set Pass or Fail",
  "Missing or other :: Use the Other findings tab, at the far right of the tester tabs",
].join("\n");
// Turns a list of dropped files into import "sources" (one per CSV file or spreadsheet tab).
var parseImportFiles = async (e) => {
  let t = [];
  for (let a of e) {
    if (/\.(xlsx|xlsm|xls|ods)$/i.test(a.name)) {
      t.push(...(await parseWorkbookFile(a)));
    } else {
      let r = await parseCsvFile(a);
      t.push(
        r.error
          ? {
              name: a.name,
              skipped: r.error,
            }
          : {
              name: a.name,
              ...r,
            },
      );
    }
  }
  return t.map((a, r) => ({
    ...a,
    key: `${r}:${a.name}`,
    include: !a.skipped && !a.defaultOff,
  }));
};
// Combines the ticked sources into one list of test cases for the session.
var combineImportSources = (e) => {
  let t = e.filter((l) => l.include && l.testCases);
  if (t.length === 0) {
    return null;
  }
  let a = t.flatMap((l) => l.testCases).map((l, i) => ({
    ...l,
    position: i,
  }));
  let r = Array.from(new Set(t.flatMap((l) => l.testers || [])));
  let o = t.find((l) => l.testerColHeader && l.testerColHeader !== "Tester")?.testerColHeader || "Tester";
  let l = {};
  a.forEach((i) => {
    if (i.testId) l[i.testId] = (l[i.testId] || 0) + 1;
  });
  return {
    testCases: a,
    testers: r,
    testerColHeader: o,
    duplicateIds: Object.keys(l).filter((i) => l[i] > 1),
  };
};
// ---------------------------------------------------------------------------
// Re-upload an updated sheet into an existing session ("resync").
// Tests are matched by module (tab) + test ID; results always stay attached.
// ---------------------------------------------------------------------------
var RESYNC_FIELDS = [
  "module",
  "feature",
  "title",
  "pre_conditions",
  "test_data",
  "steps",
  "expected_result",
  "downstream_check",
  "edge_case",
  "dev_branch_name",
  "focus",
  "priority",
];
var RESYNC_FIELD_LABELS = {
  module: "tab",
  feature: "feature",
  title: "title",
  pre_conditions: "preconditions",
  test_data: "test data",
  steps: "steps",
  expected_result: "expected result",
  downstream_check: "downstream check",
  edge_case: "edge case",
  dev_branch_name: "branch",
  focus: "focus area",
  priority: "priority",
};
var importedTestToRow = (e) => ({
  test_id: e.testId,
  module: e.module,
  feature: e.feature,
  title: e.title,
  pre_conditions: e.preConditions,
  test_data: e.testData,
  steps: e.steps,
  expected_result: e.expectedResult,
  downstream_check: e.downstreamCheck,
  edge_case: e.edgeCase,
  dev_branch_name: e.devBranchName,
  focus: e.focus || null,
  priority: e.priority || null,
  row_num: e.rowNum,
  initial_tester: e.initialTester,
});
var resyncNorm = (e) =>
  String(e ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
var resyncFieldValue = (e) => {
  if (e == null) return "";
  if (Array.isArray(e)) return JSON.stringify(e.map((t) => String(t ?? "").replace(/\s+/g, " ").trim()));
  if (typeof e === "object") return JSON.stringify(e);
  return String(e).replace(/\r\n/g, "\n").trim();
};
// Moves step ticks/notes to wherever the same wording now sits; drops them where the wording changed.
var remapChecksByText = (e, t, a, r, o) => {
  let l = (u) => resyncNorm(u);
  let i = {};
  let d = new Set();
  e.forEach((u, c) => {
    let p = -1;
    if (c < t.length && l(t[c]) === l(u) && !d.has(c)) {
      p = c;
    } else {
      p = t.findIndex((h, b) => !d.has(b) && l(h) === l(u));
    }
    if (p >= 0) {
      d.add(p);
      i[c] = p;
    }
  });
  let s = (u) => {
    let c = {};
    let p = 0;
    for (let [h, b] of Object.entries(u || {})) {
      let _ = o(h);
      if (_ === null) {
        c[h] = b;
        continue;
      }
      if (i[_] !== undefined) {
        c[r(i[_])] = b;
      } else {
        p++;
      }
    }
    return [c, p];
  };
  let [n, m] = s(a.checks);
  let [f, g] = s(a.notes);
  return { checks: n, notes: f, dropped: m + g };
};
var stepKeyIndex = (e) => (/^\d+$/.test(e) ? parseInt(e, 10) : null);
var expKeyIndex = (e) => {
  let t = /^exp-(\d+)$/.exec(e);
  return t ? parseInt(t[1], 10) : null;
};
var expectedItemsOf = (e) => parseExpectedChecklist(e)?.items || [];
// existing: all test_cases rows in the session (including removed). sources: from parseImportFiles.
var computeResyncPlan = (e, t) => {
  let a = t.filter((v) => v.include && v.testCases);
  let r = a.flatMap((v) => v.testCases.map((k) => ({ ...k, source: v.name })));
  let o = new Set(r.map((v) => resyncNorm(v.module)));
  let s = (v, k) => {
    let C = {};
    v.forEach((m) => {
      let f = resyncNorm(k(m));
      if (f) C[f] = (C[f] || 0) + 1;
    });
    return C;
  };
  let l = s(e, (v) => v.test_id);
  let i = s(r, (v) => v.testId);
  let u = new Set();
  let d = r.map((v) => {
    let k = resyncNorm(v.testId);
    let C = resyncNorm(v.module);
    let m = e.find(
      (w) =>
        !u.has(w.id) &&
        resyncNorm(w.module) === C &&
        (k ? resyncNorm(w.test_id) === k : !resyncNorm(w.test_id) && resyncNorm(w.title) === resyncNorm(v.title)),
    );
    let f = false;
    if (!m && k && i[k] === 1 && l[k] === 1) {
      m = e.find((w) => !u.has(w.id) && resyncNorm(w.test_id) === k);
      f = !!m;
    }
    if (m) u.add(m.id);
    let g = importedTestToRow(v);
    if (!m) return { incoming: v, row: g, kind: "new" };
    let w = RESYNC_FIELDS.filter((T) => resyncFieldValue(m[T]) !== resyncFieldValue(g[T]));
    return {
      incoming: v,
      row: g,
      existing: m,
      kind: "match",
      moved: f || resyncNorm(m.module) !== C,
      restored: !!m.removed_at,
      changedFields: w,
      contentChanged: w.includes("steps") || w.includes("expected_result"),
    };
  });
  let c = e.filter((v) => !u.has(v.id) && !v.removed_at && o.has(resyncNorm(v.module)));
  let p = e.filter((v) => !u.has(v.id) && !v.removed_at && !o.has(resyncNorm(v.module)));
  // Final order: the uploaded tests follow the sheet's row order exactly (across all ticked tabs),
  // placed where those tests already sat in the session. Tests from tabs that weren't uploaded
  // keep their place before or after them.
  let h = [...e].filter((v) => !v.removed_at).sort((v, k) => (v.position ?? 0) - (k.position ?? 0));
  let rank = new Map(h.map((v, k) => [v.id, k]));
  let anchor = Infinity;
  h.forEach((v, k) => {
    if (u.has(v.id) || o.has(resyncNorm(v.module))) anchor = Math.min(anchor, k);
  });
  let keepBefore = p.filter((v) => rank.get(v.id) < anchor).sort((v, k) => rank.get(v.id) - rank.get(k.id));
  let keepAfter = p.filter((v) => !(rank.get(v.id) < anchor)).sort((v, k) => rank.get(v.id) - rank.get(k.id));
  let I = [
    ...keepBefore.map((v) => ({ kind: "keep", existing: v })),
    ...d,
    ...keepAfter.map((v) => ({ kind: "keep", existing: v })),
  ];
  let x = new Map();
  I.forEach((v, k) => {
    if (v.existing) x.set(v.existing.id, k);
    v.position = k;
  });
  let perSource = a.map((v) => {
    let k = d.filter((m) => m.incoming.source === v.name);
    let C = (m) => k.filter(m).length;
    let m = e.some((f) => !f.removed_at && k.some((g) => resyncNorm(g.incoming.module) === resyncNorm(f.module)));
    return {
      name: v.name,
      isNewTab: !m && !k.some((f) => f.kind === "match"),
      total: k.length,
      added: C((f) => f.kind === "new"),
      updated: C((f) => f.kind === "match" && f.changedFields.length > 0 && !f.moved && !f.restored),
      moved: C((f) => f.kind === "match" && f.moved),
      restored: C((f) => f.kind === "match" && f.restored),
      removed: c.filter((f) => k.some((g) => resyncNorm(g.incoming.module) === resyncNorm(f.module))).length,
    };
  });
  let leftAlone = [];
  p.forEach((v) => {
    if (!leftAlone.includes(v.module)) leftAlone.push(v.module);
  });
  return {
    entries: d,
    ordered: I,
    added: d.filter((v) => v.kind === "new"),
    updated: d.filter((v) => v.kind === "match" && v.changedFields.length > 0 && !v.moved && !v.restored),
    moved: d.filter((v) => v.kind === "match" && v.moved),
    restored: d.filter((v) => v.kind === "match" && v.restored),
    unchanged: d.filter((v) => v.kind === "match" && v.changedFields.length === 0 && !v.restored),
    removed: c,
    leftAlone,
    leftAloneCount: p.length,
    perSource,
    hasChanges:
      d.some((v) => v.kind === "new" || v.restored || v.changedFields.length > 0) ||
      c.length > 0 ||
      I.some((v) => v.existing && v.existing.position !== v.position),
  };
};
// Writes the plan: inserts new tests, updates changed ones, hides removed ones, and keeps
// every finding attached (step/expected ticks follow their wording).
var applyResyncPlan = async (e, t, a) => {
  let r = new Date().toISOString();
  // test case id -> every tester's finding for it
  let o = {};
  (a || []).forEach((m) => {
    (o[m.test_case_id] ||= []).push(m);
  });
  let l = [];
  let i = [];
  let u = [];
  let d = 0;
  let c = 0;
  t.ordered.forEach((m) => {
    if (m.kind === "new") {
      l.push({ session_id: e.id, position: m.position, ...m.row });
      return;
    }
    let f = m.existing;
    let g = { ...f, position: m.position };
    if (m.kind === "match") {
      let { initial_tester: w, ...T } = m.row;
      Object.assign(g, T, { removed_at: null });
      let anyWork = false;
      (m.contentChanged ? o[f.id] || [] : []).forEach((A) => {
        let j = { checks: A.step_checks || {}, notes: A.step_notes || {} };
        let M = remapChecksByText(f.steps || [], m.row.steps || [], j, (V) => String(V), stepKeyIndex);
        let W = remapChecksByText(
          expectedItemsOf(f.expected_result),
          expectedItemsOf(m.row.expected_result),
          M,
          (V) => `exp-${V}`,
          expKeyIndex,
        );
        let F = M.dropped + W.dropped;
        if (JSON.stringify(W.checks) !== JSON.stringify(A.step_checks || {}) || JSON.stringify(W.notes) !== JSON.stringify(A.step_notes || {})) {
          u.push({ ...A, step_checks: W.checks, step_notes: W.notes });
        }
        d += F;
        let se = (A.status && A.status !== "Not Tested") || Object.keys(A.step_checks || {}).length > 0 || Object.keys(A.step_notes || {}).length > 0;
        if (se) anyWork = true;
      });
      if (anyWork) {
        g.content_updated_at = r;
        c++;
      }
    }
    if (JSON.stringify(g) !== JSON.stringify(f)) i.push(g);
  });
  t.removed.forEach((m) => {
    i.push({ ...m, removed_at: r, position: t.ordered.length + (m.position ?? 0) });
  });
  let p = async (m, f, g) => {
    for (let w = 0; w < f.length; w += 200) {
      let { error: T } = await g(supabase.from(m), f.slice(w, w + 200));
      if (T) throw T;
    }
  };
  await p("test_cases", i, (m, f) => m.upsert(f));
  await p("test_cases", l, (m, f) => m.insert(f));
  await p("findings", u, (m, f) => m.upsert(f, { onConflict: "test_case_id,tester_name" }));
  return { inserted: l.length, updated: i.length, droppedTicks: d, flagged: c };
};
// True when the sheet changed this test's steps/expected result after the tester last touched it.
var sheetUpdateUnseen = (e, t) =>
  !!e?.content_updated_at && (!t?.updated_at || new Date(t.updated_at) < new Date(e.content_updated_at));
function LightApp() {
  let [e, t] = useState([]);
  let [a, r] = useState({});
  let [o, s] = useState(0);
  let [l, i] = useState(true);
  let [u, d] = useState("");
  let [c, p] = useState("All");
  let [h, b] = useState(null);
  let [_, S] = useState(false);
  let [I, x] = useState("all");
  let [g, v] = useState(false);
  let [k, C] = useState(false);
  let [m, f] = useState([]);
  let [w, T] = useState("");
  let [A, j] = useState(false);
  let [M, W] = useState(false);
  let [V, F] = useState(false);
  let [se, E] = useState(null);
  let [D, O] = useState(null);
  let [B, ne] = useState(false);
  let [he, ie] = useState(0);
  let [ue, pe] = useState("");
  let [me, Y] = useState(null);
  let fe = useRef(null);
  let Ce = useRef(null);
  let be = useRef(null);
  let xe = useRef(null);
  useEffect(() => {
    (async () => {
      try {
        let L = await window.storage.get("test_data");
        if (L?.value) {
          let R = JSON.parse(L.value);
          let J = (R.testCases || []).map((Z, le) => ({
            ...Z,
            __rowNum: Z.__rowNum || le + 2,
            __steps:
              Z.__steps && Array.isArray(Z.__steps) && Z.__steps.length > 0 ? Z.__steps : parseSteps(Z.Steps),
          }));
          t(J);
          r(R.findings || {});
          s(R.currentIdx || 0);
          f(R.testers || []);
          T(R.lastUsedTester || "");
          if (Array.isArray(R.focusedIds) && R.focusedIds.length > 0) {
            b(new Set(R.focusedIds));
          }
        }
      } catch {
      } finally {
        v(true);
      }
    })();
  }, []);
  useEffect(() => {
    x(h ? "focused" : "all");
  }, [h]);
  useEffect(() => {
    if (!g || e.length === 0) {
      return;
    }
    let L = setTimeout(async () => {
      try {
        await window.storage.set(
          "test_data",
          JSON.stringify({
            testCases: e,
            findings: a,
            currentIdx: o,
            testers: m,
            lastUsedTester: w,
            focusedIds: h ? [...h] : null,
          }),
        );
      } catch (R) {
        console.error("Save failed", R);
      }
    }, 500);
    return () => clearTimeout(L);
  }, [e, a, o, m, w, h, g]);
  let $ = (L, R) =>
    L
      ? new Promise((J) => {
          Papa.parse(L, {
            header: true,
            dynamicTyping: false,
            skipEmptyLines: true,
            transformHeader: (Z) => Z.trim(),
            complete: (Z) => {
              let le = (Z.errors || []).filter(
                (Te) =>
                  Te.type === "Quotes" || Te.type === "FieldMismatch" || Te.code === "UndetectableDelimiter",
              );
              if (le.length > 0) {
                J({
                  error: `CSV could not be parsed: ${le[0].message || le[0].code}. Make sure your file is a valid CSV (no markdown fences, no preamble text).`,
                });
                return;
              }
              let ke = (Z.meta?.fields || []).map((Te) => Te.trim());
              let Ee = ["Module", "ID", "Title", "Steps"].filter((Te) => !ke.includes(Te));
              if (Ee.length > 0) {
                J({
                  error: `Missing required column(s): ${Ee.join(", ")}. The first row of your CSV must contain the headers: ID, Module, Feature, Title, Tester [...], Pre-conditions, Test Data, Steps, Expected Result, Downstream Check, Edge Case, Pass/Fail, Tester Notes, Bug Severity (P0/ P1 / P2), Other Observations.`,
                });
                return;
              }
              let at = ke.find((Te) => /^Tester\s*\[/i.test(Te)) || "Tester";
              let He = parseTesterMap(at);
              let Ne = Object.values(He);
              let _e = Z.data
                .map((Te, wa) => ({
                  ...Te,
                  __rowNum: wa + 2,
                }))
                .filter((Te) =>
                  Object.entries(Te).some(([wa, gr]) => !wa.startsWith("__") && gr && String(gr).trim()),
                )
                .map((Te, wa) => ({
                  ...Te,
                  __id: Te.ID || `row-${wa}`,
                  __steps: parseSteps(Te.Steps),
                  __testerCol: at,
                }));
              if (_e.length === 0) {
                J({
                  error:
                    "The CSV has the correct headers but no test case rows were found. Make sure each row has data in at least the Module, ID, Title, or Steps columns.",
                });
                return;
              }
              t(_e);
              let Ae = {};
              _e.forEach((Te) => {
                let wa = Te["Pass/Fail"];
                let gr = isEmptyValue(wa) ? "Not Tested" : String(wa).trim();
                let Ba = Te[at];
                let xr = isEmptyValue(Ba) ? "" : He[String(Ba).trim()] || String(Ba).trim();
                let vi = isEmptyValue(Te["Tester Notes"]) ? "" : Te["Tester Notes"];
                let mn = isEmptyValue(Te["Bug Severity (P0/ P1 / P2)"])
                  ? ""
                  : String(Te["Bug Severity (P0/ P1 / P2)"]).trim();
                let Xg = isEmptyValue(Te["Other Observations"]) ? "" : Te["Other Observations"];
                let Nc = Te.Recordings;
                let Qg = isEmptyValue(Nc)
                  ? []
                  : String(Nc)
                      .split(/[;\n]/)
                      .map((yi) => yi.trim())
                      .filter(Boolean)
                      .map((yi) => ({
                        url: yi,
                      }));
                Ae[Te.__id] = makeFinding({
                  status: gr,
                  testedBy: xr,
                  notes: vi,
                  bugSeverity: mn,
                  otherObservations: Xg,
                  recordings: Qg,
                });
              });
              r(Ae);
              let hr = [...new Set([...(R || []), ...Ne])];
              f(hr);
              s(0);
              b(null);
              J({
                success: true,
                count: _e.length,
              });
            },
            error: (Z) => {
              J({
                error: "Error reading CSV file: " + Z.message,
              });
            },
          });
        })
      : {
          error: "No file provided.",
        };
  let H = (L, R, J) => {
    r((Z) => {
      let ke = {
        ...(Z[L] || makeFinding()),
        [R]: J,
      };
      if (R === "status" && !isFailureStatus(J)) {
        ke.bugSeverity = "";
      }
      return {
        ...Z,
        [L]: ke,
      };
    });
  };
  let K = (L, R, J) => {
    r((Z) => {
      let le = Z[L] || makeFinding();
      return {
        ...Z,
        [L]: {
          ...le,
          stepNotes: {
            ...(le.stepNotes || {}),
            [R]: J,
          },
        },
      };
    });
  };
  let te = (L, R) => {
    r((J) => {
      let Z = J[L] || makeFinding();
      let le = (Z.stepChecks || {})[R];
      let ke = {
        ...(Z.stepChecks || {}),
      };
      if (le === "done" || le === true) {
        delete ke[R];
      } else {
        ke[R] = "done";
      }
      return {
        ...J,
        [L]: {
          ...Z,
          stepChecks: ke,
        },
      };
    });
  };
  let P = (L, R) => {
    H(L, "testedBy", R);
    if (R) {
      T(R);
    }
  };
  let X = (L) => {
    t((R) =>
      R.map((J, Z) => {
        if (Z !== o) {
          return J;
        }
        let le = L([...(J.__steps || [])]);
        return {
          ...J,
          __steps: le,
          Steps: stepsToText(le),
        };
      }),
    );
  };
  let ve = (L) => {
    let R = e[o]?.__id;
    if (!R) {
      return;
    }
    let J = (Z) => {
      if (!Z) {
        return {};
      }
      let le = [];
      Object.keys(Z).forEach((Ee) => {
        let at = parseInt(Ee, 10);
        if (!isNaN(at)) {
          le[at] = Z[Ee];
        }
      });
      let ke = L(le);
      let Ge = {};
      ke.forEach((Ee, at) => {
        if (Ee !== undefined) {
          Ge[at] = Ee;
        }
      });
      return Ge;
    };
    r((Z) => {
      let le = Z[R];
      if (le) {
        return {
          ...Z,
          [R]: {
            ...le,
            stepChecks: J(le.stepChecks),
            stepNotes: J(le.stepNotes),
            stepNoteOpen: J(le.stepNoteOpen),
          },
        };
      } else {
        return Z;
      }
    });
  };
  let de = (L, R) =>
    X((J) => {
      J[L] = R;
      return J;
    });
  let N = () => X((L) => [...L, ""]);
  let G = (L) => {
    X((R) => R.filter((J, Z) => Z !== L));
    ve((R) => {
      R.splice(L, 1);
      return R;
    });
  };
  let Q = (L, R) => {
    if (L !== R && L != null && R != null) {
      X((J) => {
        let [Z] = J.splice(L, 1);
        J.splice(R, 0, Z);
        return J;
      });
      ve((J) => {
        let [Z] = J.splice(L, 1);
        J.splice(R, 0, Z);
        return J;
      });
    }
  };
  useEffect(() => {
    if (e.length === 0) {
      return;
    }
    let L = e[o];
    if (!L) {
      return;
    }
    let R = a[L.__id];
    if (R && !R.testedBy && w) {
      H(L.__id, "testedBy", w);
    }
  }, [o, e.length]);
  let z = async (L, R) => {
    let Z = Array.from(R)
      .filter((ke) => ke.type.startsWith("image/"))
      .map(
        (ke) =>
          new Promise((Ge) => {
            let Ee = new FileReader();
            Ee.onload = (at) =>
              Ge({
                name: ke.name,
                data: at.target.result,
                size: ke.size,
                addedAt: Date.now() + Math.random(),
              });
            Ee.readAsDataURL(ke);
          }),
      );
    let le = await Promise.all(Z);
    r((ke) => {
      let Ge = ke[L] || makeFinding();
      return {
        ...ke,
        [L]: {
          ...Ge,
          screenshots: [...(Ge.screenshots || []), ...le],
        },
      };
    });
  };
  let re = (L, R) => {
    r((J) => {
      let Z = J[L];
      if (Z) {
        return {
          ...J,
          [L]: {
            ...Z,
            screenshots: Z.screenshots.filter((le, ke) => ke !== R),
          },
        };
      } else {
        return J;
      }
    });
  };
  useEffect(() => {
    let L = (R) => {
      if (e.length === 0) {
        return;
      }
      let J = R.clipboardData?.items;
      if (!J) {
        return;
      }
      let Z = [];
      for (let le of J) {
        if (le.type.startsWith("image/")) {
          let ke = le.getAsFile();
          if (ke) {
            Z.push(ke);
          }
        }
      }
      if (Z.length > 0) {
        R.preventDefault();
        let le = e[o]?.__id;
        if (le) {
          z(le, Z);
        }
      }
    };
    window.addEventListener("paste", L);
    return () => window.removeEventListener("paste", L);
  }, [e, o]);
  let ce = async () => {
    W(false);
    t([]);
    r({});
    s(0);
    f([]);
    T("");
    d("");
    p("All");
    b(null);
    j(false);
    ie(0);
    Y(null);
    try {
      await window.storage.delete("test_data");
    } catch {}
    try {
      let L = await window.storage.list("");
      if (L?.keys) {
        for (let R of L.keys) {
          try {
            await window.storage.delete(R);
          } catch {}
        }
      }
    } catch {}
  };
  let Le = () => {
    try {
      let L = (_e) =>
        String(_e ?? "").replace(
          /[&<>"']/g,
          (Ae) =>
            ({
              "&": "&amp;",
              "<": "&lt;",
              ">": "&gt;",
              '"': "&quot;",
              "'": "&#39;",
            })[Ae],
        );
      let R = I === "focused" && h ? e.filter((_e) => h.has(_e.__id)) : e;
      let J = {
        generatedAt: new Date().toISOString(),
        totalAllTests: e.length,
        isFocused: I === "focused" && !!h,
        tests: R.map((_e) => {
          let Ae = a[_e.__id] || makeFinding();
          return {
            id: _e.ID || `TC-${_e.__rowNum || ""}`,
            rowNum: _e.__rowNum,
            title: _e.Title || "Untitled",
            module: _e.Module || "",
            feature: _e.Feature || "",
            preConditions: _e["Pre-conditions"] || "",
            testData: _e["Test Data"] || "",
            steps: _e.__steps || [],
            expectedResult: _e["Expected Result"] || "",
            downstreamCheck: _e["Downstream Check"] || "",
            edgeCase: _e["Edge Case"] || "",
            status: Ae.status || "Not Tested",
            bugSeverity: (isFailureStatus(Ae.status) && Ae.bugSeverity) || "",
            testedBy: Ae.testedBy || "",
            notes: Ae.notes || "",
            otherObservations: Ae.otherObservations || "",
            stepChecks: Ae.stepChecks || {},
            stepNotes: Ae.stepNotes || {},
            screenshots: (Ae.screenshots || []).map((hr) => ({
              data: hr.data,
              name: hr.name,
            })),
            recordings: (Ae.recordings || []).map((hr) => ({
              url: hr.url,
            })),
          };
        }),
      };
      let Z = JSON.stringify(J).replace(/<\/script/gi, "<\\/script");
      let le = `Test Case Report \u2014 ${new Date().toLocaleDateString()}`;
      let ke = `Generated ${new Date().toLocaleString()} \xB7 ${R.length} test${R.length === 1 ? "" : "s"}${I === "focused" && h ? ` (focused subset of ${e.length})` : ""} \xB7 ${EDITION} edition`;
      let Ee = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${L(le)}</title>
<style>
  *, *::before, *::after { box-sizing: border-box; }
  html, body { margin: 0; padding: 0; height: 100%; background: #030712; color: #f3f4f6; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, system-ui, sans-serif; font-size: 14px; line-height: 1.5; }
  /* Dark-mode scrollbars to match the app theme */
  * { scrollbar-width: thin; scrollbar-color: #374151 transparent; }
  *::-webkit-scrollbar { width: 10px; height: 10px; }
  *::-webkit-scrollbar-track { background: transparent; }
  *::-webkit-scrollbar-thumb { background: #374151; border-radius: 2px; border: 2px solid transparent; background-clip: padding-box; }
  *::-webkit-scrollbar-thumb:hover { background: #4b5563; background-clip: padding-box; border: 2px solid transparent; }
  *::-webkit-scrollbar-corner { background: transparent; }
  .app { display: flex; flex-direction: column; height: 100vh; overflow: hidden; }
  .app-header { display: flex; align-items: center; justify-content: space-between; gap: 16px; padding: 14px 24px; background: #111827; border-bottom: 1px solid #1f2937; flex-wrap: wrap; flex-shrink: 0; }
  .app-header h1 { margin: 0; font-size: 16px; font-weight: 700; color: #f3f4f6; }
  .app-header .subtitle { font-size: 12px; color: #9ca3af; margin-top: 2px; }
  .progress-block { display: flex; flex-direction: column; align-items: flex-end; gap: 4px; min-width: 200px; }
  #progress-text { font-size: 12px; color: #9ca3af; font-variant-numeric: tabular-nums; }
  .progress-bar { width: 200px; height: 4px; background: #1f2937; border-radius: 2px; overflow: hidden; }
  #progress-fill { height: 100%; background: #818cf8; width: 0%; transition: width 0.2s; }

  .layout { flex: 1; display: grid; grid-template-columns: 320px 1fr; min-height: 0; }
  .sidebar { background: #111827; border-right: 1px solid #1f2937; display: flex; flex-direction: column; min-height: 0; overflow: hidden; }
  .sidebar-controls { padding: 12px; border-bottom: 1px solid #1f2937; display: flex; flex-direction: column; gap: 8px; flex-shrink: 0; }
  #search-input, #filter-select { width: 100%; background: #1f2937; border: 1px solid #374151; color: #f3f4f6; padding: 8px 10px; font-size: 13px; border-radius: 2px; font-family: inherit; }
  #filter-select { appearance: none; -webkit-appearance: none; -moz-appearance: none; padding-right: 28px; background-image: url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'><path d='M3 4.5l3 3 3-3' stroke='%239ca3af' stroke-width='1.5' fill='none' stroke-linecap='round' stroke-linejoin='round'/></svg>"); background-repeat: no-repeat; background-position: right 10px center; background-size: 10px; cursor: pointer; }
  #filter-select::-ms-expand { display: none; }
  #filter-select option { background: #1f2937; color: #f3f4f6; }
  #search-input:focus, #filter-select:focus { outline: none; border-color: #818cf8; }
  #search-input::placeholder { color: #6b7280; }
  .test-list { flex: 1; overflow-y: auto; min-height: 0; }
  .empty { padding: 24px; text-align: center; color: #6b7280; font-size: 13px; }

  .sb-row { width: 100%; display: flex; align-items: flex-start; gap: 10px; padding: 10px 12px; background: transparent; border: none; border-bottom: 1px solid #1f2937; border-left: 3px solid transparent; color: inherit; cursor: pointer; text-align: left; font-family: inherit; transition: background 0.1s; }
  .sb-row:hover { background: #1f2937; }
  .sb-row.active { background: #1e1b4b; border-left-color: #818cf8; }
  .sb-row.done { opacity: 0.55; }
  .sb-row.done.active { opacity: 1; }
  .sb-dot { width: 8px; height: 8px; border-radius: 50%; margin-top: 6px; flex-shrink: 0; }
  .dot-Pass { background: #22c55e; }
  .dot-Fail, .dot-Fail-Blocked { background: #F05D5D; }
  .dot-Blocked { background: #f97316; }
  .dot-Partial-Pass { background: #eab308; }
  .dot-In-Progress { background: #3b82f6; }
  .dot-Not-Tested { background: #4b5563; }
  .sb-body { flex: 1; min-width: 0; }
  .sb-meta { display: flex; align-items: center; gap: 8px; margin-bottom: 2px; font-size: 11px; color: #9ca3af; }
  .sb-id { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; color: #818cf8; }
  .sb-mod { color: #6b7280; }
  .sb-title { font-size: 13px; color: #e5e7eb; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .sb-row.active .sb-title { color: #f3f4f6; font-weight: 600; }
  .sb-check { width: 16px; height: 16px; border: 1.5px solid #374151; border-radius: 2px; display: flex; align-items: center; justify-content: center; font-size: 10px; color: transparent; flex-shrink: 0; margin-top: 2px; }
  .sb-check.on { background: #4f46e5; border-color: #4f46e5; color: white; }

  .detail-panel { padding: 32px 36px; overflow-y: auto; max-width: 100%; min-height: 0; }
  .placeholder { color: #6b7280; padding: 60px 24px; text-align: center; font-size: 14px; }
  .detail-inner { max-width: 1400px; }
  .detail-cols { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 36px; align-items: start; }
  .detail-col { min-width: 0; }
  @media (min-width: 1201px) {
    .detail-col > .field:first-child, .detail-col > .findings:first-child { margin-top: 0; }
  }
  .detail-header { display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; padding-bottom: 16px; border-bottom: 1px solid #1f2937; margin-bottom: 20px; flex-wrap: wrap; }
  .breadcrumb { display: flex; align-items: center; gap: 6px; font-size: 12px; color: #9ca3af; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; margin-bottom: 6px; flex-wrap: wrap; }
  .row-num { background: #1f2937; color: #9ca3af; padding: 1px 6px; border-radius: 2px; font-size: 10px; margin-right: 6px; }
  .bc-id { color: #818cf8; }
  .bc-sep { color: #4b5563; }
  .detail-title { margin: 0; font-size: 22px; font-weight: 700; color: #f3f4f6; line-height: 1.3; }
  .detail-head-right { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }
  .badge-stack { display: inline-flex; gap: 6px; align-items: center; }

  .badge { display: inline-block; padding: 3px 10px; border-radius: 2px; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.4px; }
  .badge-Pass { background: rgba(34, 197, 94, 0.15); color: #4ade80; border: 1px solid rgba(34, 197, 94, 0.3); }
  .badge-Fail, .badge-Fail-Blocked { background: rgba(240, 93, 93, 0.15); color: #FF8F8F; border: 1px solid rgba(240, 93, 93, 0.3); }
  .badge-Blocked { background: rgba(249, 115, 22, 0.15); color: #fb923c; border: 1px solid rgba(249, 115, 22, 0.3); }
  .badge-Partial-Pass { background: rgba(234, 179, 8, 0.15); color: #facc15; border: 1px solid rgba(234, 179, 8, 0.3); }
  .badge-In-Progress { background: rgba(59, 130, 246, 0.15); color: #60a5fa; border: 1px solid rgba(59, 130, 246, 0.3); }
  .badge-Not-Tested { background: rgba(75, 85, 99, 0.2); color: #9ca3af; border: 1px solid rgba(75, 85, 99, 0.4); }
  .badge-P0 { background: rgba(240, 93, 93, 0.2); color: #FF8F8F; border: 1px solid rgba(240, 93, 93, 0.4); }
  .badge-P1 { background: rgba(249, 115, 22, 0.2); color: #fdba74; border: 1px solid rgba(249, 115, 22, 0.4); }
  .badge-P2 { background: rgba(234, 179, 8, 0.2); color: #fde047; border: 1px solid rgba(234, 179, 8, 0.4); }

  .done-toggle { display: inline-flex; align-items: center; gap: 8px; padding: 6px 12px; background: #1f2937; border: 1px solid #374151; border-radius: 2px; cursor: pointer; user-select: none; font-size: 12px; color: #d1d5db; transition: all 0.1s; }
  .done-toggle:hover { background: #374151; }
  .done-toggle.on { background: #4f46e5; border-color: #4f46e5; color: white; }
  .done-toggle input { display: none; }
  .done-box { width: 14px; height: 14px; border: 1.5px solid currentColor; border-radius: 2px; display: inline-flex; align-items: center; justify-content: center; font-size: 9px; line-height: 1; }
  .done-toggle.on .done-box { background: white; color: #4f46e5; }
  .done-label { font-weight: 600; }

  .field { margin-bottom: 18px; }
  .field-label { font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.7px; color: #9ca3af; margin-bottom: 6px; }
  .field-value { color: #e5e7eb; white-space: pre-wrap; line-height: 1.55; word-wrap: break-word; }
  .field-highlight .field-label { color: #fbbf24; }
  .field-highlight .field-value { background: rgba(251, 191, 36, 0.08); border-left: 3px solid #f59e0b; padding: 10px 14px; border-radius: 2px; color: #fde68a; }

  code.path { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 12px; background: #1f2937; color: #a5b4fc; border: 1px solid #374151; border-radius: 2px; padding: 1px 5px; word-break: break-all; }

  .steps { display: flex; flex-direction: column; gap: 6px; }
  .step { display: flex; gap: 10px; align-items: flex-start; padding: 10px 12px; background: #111827; border: 1px solid #1f2937; border-radius: 2px; }
  .step-done { background: rgba(34, 197, 94, 0.06); border-color: rgba(34, 197, 94, 0.25); }
  .step-blocked { background: rgba(240, 93, 93, 0.06); border-color: rgba(240, 93, 93, 0.25); }
  .step-mark { width: 18px; height: 18px; border-radius: 2px; border: 1.5px solid #374151; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; font-size: 11px; font-weight: bold; color: transparent; }
  .step-done .step-mark { background: #16a34a; border-color: #16a34a; color: white; }
  .step-blocked .step-mark { background: #D93B3B; border-color: #D93B3B; color: white; }
  .step-num { color: #818cf8; font-weight: 700; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; min-width: 22px; font-size: 13px; flex-shrink: 0; padding-top: 1px; }
  .step-body { flex: 1; min-width: 0; }
  .step-text { color: #e5e7eb; line-height: 1.55; }
  .step-blocked-tag { color: #FF8F8F; font-size: 11px; font-weight: 600; margin-left: 4px; }
  .step-note { margin-top: 6px; background: rgba(251, 191, 36, 0.08); border-left: 3px solid #f59e0b; padding: 6px 10px; font-size: 12px; color: #fde68a; border-radius: 2px; white-space: pre-wrap; }

  .findings { margin-top: 28px; padding: 18px; background: #111827; border: 1px solid #1f2937; border-radius: 2px; }
  .findings-title { margin: 0 0 16px 0; font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.7px; color: #a5b4fc; }
  .finding-row { margin-bottom: 14px; }
  .finding-row:last-child { margin-bottom: 0; }
  .finding-value { background: #0a0f1d; border: 1px solid #1f2937; padding: 8px 12px; border-radius: 2px; color: #e5e7eb; white-space: pre-wrap; line-height: 1.55; word-wrap: break-word; }
  .finding-value.empty em { color: #6b7280; font-style: italic; }
  .finding-value-inline { display: flex; gap: 6px; align-items: center; }

  .rec-list { display: flex; flex-direction: column; gap: 14px; margin-top: 8px; }
  .rec { background: #0a0f1d; border: 1px solid #1f2937; border-radius: 2px; overflow: hidden; }
  .rec-embed { position: relative; width: 100%; padding-bottom: 56.25%; height: 0; background: #000; }
  .rec-embed iframe, .rec-embed video { position: absolute; top: 0; left: 0; width: 100%; height: 100%; border: 0; }
  .rec-meta { display: flex; align-items: center; gap: 10px; padding: 8px 12px; background: #1f2937; border-top: 1px solid #1f2937; font-size: 12px; }
  .rec-host-link .rec-meta, .rec:not(:has(.rec-embed)) .rec-meta { border-top: none; }
  .rec-badge { font-size: 10px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.4px; padding: 2px 8px; background: #111827; color: #a5b4fc; border: 1px solid #374151; border-radius: 2px; flex-shrink: 0; }
  .rec-host-loom .rec-badge { color: #c4b5fd; border-color: rgba(196,181,253,0.3); }
  .rec-host-youtube .rec-badge { color: #FF8F8F; border-color: rgba(252,165,165,0.3); }
  .rec-host-vimeo .rec-badge { color: #67e8f9; border-color: rgba(103,232,249,0.3); }
  .rec-host-drive .rec-badge { color: #fde047; border-color: rgba(253,224,71,0.3); }
  .rec-link { color: #9ca3af; text-decoration: none; word-break: break-all; flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .rec-link:hover { color: #a5b4fc; text-decoration: underline; }
  .ss-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr)); gap: 12px; margin-top: 8px; }
  .ss { position: relative; background: #0a0f1d; border: 1px solid #1f2937; border-radius: 2px; overflow: hidden; cursor: zoom-in; margin: 0; transition: transform 0.1s; }
  .ss:hover { transform: translateY(-1px); border-color: #374151; }
  .ss-fig { position: absolute; top: 6px; left: 6px; background: #4f46e5; color: white; font-size: 10px; font-weight: 700; padding: 2px 6px; border-radius: 2px; z-index: 1; }
  .ss img { width: 100%; height: auto; display: block; }
  .ss figcaption { padding: 6px 8px; font-size: 11px; color: #9ca3af; word-break: break-all; background: #1f2937; }

  .lightbox { position: fixed; inset: 0; background: rgba(0, 0, 0, 0.92); display: none; align-items: center; justify-content: center; z-index: 9999; padding: 24px; cursor: zoom-out; }
  .lightbox.open { display: flex; }
  .lightbox img { max-width: 100%; max-height: 90vh; border-radius: 2px; box-shadow: 0 20px 50px rgba(0,0,0,0.6); }
  .lightbox-close { position: absolute; top: 16px; right: 16px; width: 40px; height: 40px; background: rgba(255,255,255,0.1); color: white; border: none; border-radius: 2px; cursor: pointer; font-size: 22px; }
  .lightbox-close:hover { background: rgba(255,255,255,0.2); }
  .lightbox-caption { position: absolute; bottom: 24px; left: 50%; transform: translateX(-50%); color: #d1d5db; background: rgba(0,0,0,0.7); padding: 8px 16px; border-radius: 2px; font-size: 13px; max-width: 80%; text-align: center; word-break: break-all; }

  @media (max-width: 1200px) {
    .detail-cols { grid-template-columns: minmax(0, 1fr); gap: 0; }
  }

  @media (max-width: 768px) {
    .app { height: auto; min-height: 100vh; overflow: visible; }
    .layout { grid-template-columns: 1fr; }
    .sidebar { max-height: 50vh; border-right: none; border-bottom: 1px solid #1f2937; }
    .detail-panel { padding: 20px 16px; overflow-y: visible; }
    .detail-title { font-size: 18px; }
    .progress-block { min-width: auto; align-items: flex-start; }
    .progress-bar { width: 100%; }
  }
</style>
</head>
<body>
  <div class="app">
    <header class="app-header">
      <div>
        <h1>${L(le)}</h1>
        <div class="subtitle">${L(ke)}</div>
      </div>
      <div class="progress-block">
        <span id="progress-text">0 / 0 done</span>
        <div class="progress-bar"><div id="progress-fill"></div></div>
      </div>
    </header>
    <div class="layout">
      <aside class="sidebar">
        <div class="sidebar-controls">
          <input type="search" id="search-input" placeholder="Search ID, title, module\u2026">
          <select id="filter-select">
            <option value="all">All tests</option>
            <option value="failed">Failed only</option>
            <option value="notdone">Not yet done</option>
            <option value="done">Done</option>
          </select>
        </div>
        <div id="test-list" class="test-list"></div>
      </aside>
      <main id="detail-panel" class="detail-panel"></main>
    </div>
  </div>

  <div class="lightbox" id="lightbox">
    <button class="lightbox-close" id="lightbox-close">\xD7</button>
    <img id="lightbox-img" src="" alt="">
    <div class="lightbox-caption" id="lightbox-caption"></div>
  </div>

  <script type="application/json" id="report-data">${Z}<\/script>
  <script>
(function() {
  var data = JSON.parse(document.getElementById('report-data').textContent);
  var tests = data.tests;
  var STORAGE_KEY = 'tcr-report-done-v1';

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function(c) {
      return ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c];
    });
  }
  function isEmpty(v) {
    if (v == null) return true;
    var t = String(v).trim();
    return t === '' || t === '\u2014';
  }
  function isFailure(s) {
    if (!s) return false;
    var t = String(s).trim().toLowerCase();
    return t === 'fail' || t === 'blocked' || t === 'fail/blocked' || t === 'fail/ blocked';
  }
  function statusClass(s) {
    return String(s || 'Not Tested').replace(/[\\s/]+/g, '-').replace(/[^a-zA-Z0-9-]/g, '');
  }
  // Inline-code styling for URL-like paths (matches live app)
  var PATH_RE = /(?<![a-zA-Z0-9_])\\/[a-zA-Z][a-zA-Z0-9_-]*(?:\\/(?:[a-zA-Z0-9_-]+|<[a-zA-Z0-9_-]+>))*(?:\\?[a-zA-Z0-9_=&<>\\-]+)?/g;
  function fmt(text) {
    if (text == null) return '';
    return esc(text).replace(PATH_RE, function(m) { return '<code class="path">' + m + '</code>'; });
  }

  // Detect popular video hosts and build an embed URL. Mirrors the helper in
  // the live app so behaviour stays consistent.
  function detectVideoHost(rawUrl) {
    var url = String(rawUrl || '').trim();
    if (!url) return null;
    var m;
    m = url.match(/loom\\.com\\/(?:share|embed)\\/([a-zA-Z0-9]+)/);
    if (m) return { host: 'loom', label: 'Loom', embed: 'https://www.loom.com/embed/' + m[1] };
    m = url.match(/drive\\.google\\.com\\/file\\/d\\/([a-zA-Z0-9_-]+)/);
    if (m) return { host: 'drive', label: 'Google Drive', embed: 'https://drive.google.com/file/d/' + m[1] + '/preview' };
    m = url.match(/drive\\.google\\.com\\/open\\?id=([a-zA-Z0-9_-]+)/);
    if (m) return { host: 'drive', label: 'Google Drive', embed: 'https://drive.google.com/file/d/' + m[1] + '/preview' };
    m = url.match(/(?:youtube\\.com\\/watch\\?(?:[^&]*&)*v=|youtube\\.com\\/embed\\/)([a-zA-Z0-9_-]{6,})/);
    if (m) return { host: 'youtube', label: 'YouTube', embed: 'https://www.youtube.com/embed/' + m[1] };
    m = url.match(/youtu\\.be\\/([a-zA-Z0-9_-]{6,})/);
    if (m) return { host: 'youtube', label: 'YouTube', embed: 'https://www.youtube.com/embed/' + m[1] };
    m = url.match(/vimeo\\.com\\/(?:video\\/)?(\\d+)/);
    if (m) return { host: 'vimeo', label: 'Vimeo', embed: 'https://player.vimeo.com/video/' + m[1] };
    if (/\\.(mp4|webm|mov|m4v|ogg)(\\?|#|$)/i.test(url)) {
      return { host: 'file', label: 'Video file', embed: null, isVideoFile: true };
    }
    try {
      var hostName = new URL(url).hostname.replace(/^www\\./, '');
      return { host: 'link', label: hostName, embed: null };
    } catch (e) {
      return { host: 'link', label: 'Link', embed: null };
    }
  }

  function renderRecordings(list) {
    if (!list || list.length === 0) return '';
    var items = list.map(function(rec) {
      var info = detectVideoHost(rec.url);
      var label = (info && info.label) || 'Link';
      var host = (info && info.host) || 'link';
      var embedPart = '';
      if (info && info.embed) {
        embedPart = '<div class="rec-embed"><iframe src="' + esc(info.embed) + '" frameborder="0" allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; fullscreen" allowfullscreen></iframe></div>';
      } else if (info && info.isVideoFile) {
        embedPart = '<div class="rec-embed"><video controls preload="metadata" src="' + esc(rec.url) + '"></video></div>';
      }
      return '<div class="rec rec-host-' + esc(host) + '">'
        + embedPart
        + '<div class="rec-meta">'
        +   '<span class="rec-badge">' + esc(label) + '</span>'
        +   '<a class="rec-link" href="' + esc(rec.url) + '" target="_blank" rel="noopener noreferrer" title="' + esc(rec.url) + '">' + esc(rec.url) + '</a>'
        + '</div>'
        + '</div>';
    }).join('');
    return '<div class="rec-list">' + items + '</div>';
  }

  // State
  var doneMap = {};
  try {
    var raw = localStorage.getItem(STORAGE_KEY);
    if (raw) doneMap = JSON.parse(raw) || {};
  } catch (e) {}
  var selectedId = null;
  var search = '';
  var filter = 'all';

  // DOM refs
  var listEl = document.getElementById('test-list');
  var detailEl = document.getElementById('detail-panel');
  var progressTextEl = document.getElementById('progress-text');
  var progressFillEl = document.getElementById('progress-fill');
  var searchInput = document.getElementById('search-input');
  var filterSelect = document.getElementById('filter-select');

  function saveDone() {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify(doneMap)); } catch (e) {}
  }

  function getVisibleTests() {
    return tests.filter(function(t) {
      if (search) {
        var q = search.toLowerCase();
        var hay = (t.id + ' ' + t.title + ' ' + t.module + ' ' + t.feature).toLowerCase();
        if (hay.indexOf(q) === -1) return false;
      }
      if (filter === 'failed' && !isFailure(t.status)) return false;
      if (filter === 'notdone' && doneMap[t.id]) return false;
      if (filter === 'done' && !doneMap[t.id]) return false;
      return true;
    });
  }

  function renderSidebar() {
    var visible = getVisibleTests();
    if (visible.length === 0) {
      listEl.innerHTML = '<div class="empty">No tests match the current filter.</div>';
      return;
    }
    listEl.innerHTML = visible.map(function(t) {
      var done = !!doneMap[t.id];
      var active = t.id === selectedId;
      var sc = statusClass(t.status);
      return '<button type="button" class="sb-row' + (active ? ' active' : '') + (done ? ' done' : '') + '" data-id="' + esc(t.id) + '">'
        + '<span class="sb-dot dot-' + sc + '" title="' + esc(t.status) + '"></span>'
        + '<div class="sb-body">'
        +   '<div class="sb-meta"><span class="sb-id">' + esc(t.id) + '</span>'
        +   (t.module ? '<span class="sb-mod">' + esc(t.module) + '</span>' : '')
        +   '</div>'
        +   '<div class="sb-title">' + esc(t.title) + '</div>'
        + '</div>'
        + '<span class="sb-check' + (done ? ' on' : '') + '" aria-label="' + (done ? 'Done' : 'Not done') + '">' + (done ? '\u2713' : '') + '</span>'
        + '</button>';
    }).join('');
    Array.prototype.forEach.call(listEl.querySelectorAll('.sb-row'), function(btn) {
      btn.addEventListener('click', function() { selectTest(btn.getAttribute('data-id')); });
    });
  }

  function renderField(label, value, opts) {
    if (isEmpty(value)) return '';
    var highlight = opts && opts.highlight;
    return '<section class="field' + (highlight ? ' field-highlight' : '') + '">'
      + '<div class="field-label">' + esc(label) + '</div>'
      + '<div class="field-value">' + fmt(value) + '</div>'
      + '</section>';
  }

  function renderSteps(t) {
    if (!t.steps || t.steps.length === 0) return '';
    var rows = t.steps.map(function(step, idx) {
      var raw = (t.stepChecks || {})[idx];
      var state = (raw === 'done' || raw === true) ? 'done' : (raw === 'blocked' ? 'blocked' : 'none');
      var note = (t.stepNotes || {})[idx];
      var mark = state === 'done' ? '\u2713' : (state === 'blocked' ? '\u2715' : '');
      var blockedSuffix = state === 'blocked' ? ' <span class="step-blocked-tag">(unable to proceed)</span>' : '';
      return '<div class="step step-' + state + '">'
        + '<div class="step-mark">' + mark + '</div>'
        + '<div class="step-num">' + (idx + 1) + '.</div>'
        + '<div class="step-body"><div class="step-text">' + fmt(step) + blockedSuffix + '</div>'
        + (note ? '<div class="step-note"><strong>Note:</strong> ' + fmt(note) + '</div>' : '')
        + '</div></div>';
    }).join('');
    return '<section class="field"><div class="field-label">Steps</div><div class="steps">' + rows + '</div></section>';
  }

  function renderFindings(t) {
    var hasSeverity = isFailure(t.status) && t.bugSeverity;
    var screenshots = t.screenshots && t.screenshots.length > 0
      ? '<div class="ss-grid">'
        + t.screenshots.map(function(s, i) {
            return '<figure class="ss" data-src="' + esc(s.data) + '" data-name="' + esc(s.name) + '" data-fig="Fig. ' + (i + 1) + '">'
              + '<span class="ss-fig">Fig. ' + (i + 1) + '</span>'
              + '<img src="' + esc(s.data) + '" alt="' + esc(s.name) + '">'
              + '<figcaption>' + esc(s.name) + '</figcaption>'
              + '</figure>';
          }).join('')
        + '</div>'
      : '';
    var recordings = renderRecordings(t.recordings);
    return '<section class="findings">'
      + '<h3 class="findings-title">Tester Findings</h3>'
      + (t.testedBy ? '<div class="finding-row"><div class="field-label">Tester</div><div class="field-value finding-value">' + esc(t.testedBy) + '</div></div>' : '')
      + '<div class="finding-row"><div class="field-label">Tester Notes</div><div class="field-value finding-value' + (t.notes ? '' : ' empty') + '">' + (t.notes ? fmt(t.notes) : '<em>No notes</em>') + '</div></div>'
      + (t.otherObservations ? '<div class="finding-row"><div class="field-label">Other Observations</div><div class="field-value finding-value">' + fmt(t.otherObservations) + '</div></div>' : '')
      + (recordings ? '<div class="finding-row"><div class="field-label">Recordings (' + t.recordings.length + ')</div>' + recordings + '</div>' : '')
      + (screenshots ? '<div class="finding-row"><div class="field-label">Screenshots (' + t.screenshots.length + ')</div>' + screenshots + '</div>' : '')
      + '<div class="finding-row"><div class="field-label">Final Status</div><div class="finding-value-inline"><span class="badge badge-' + statusClass(t.status) + '">' + esc(t.status) + '</span>'
      + (hasSeverity ? ' <span class="badge badge-' + esc(t.bugSeverity) + '">' + esc(t.bugSeverity) + '</span>' : '')
      + '</div></div>'
      + '</section>';
  }

  function renderDetail() {
    if (!selectedId) {
      detailEl.innerHTML = '<div class="placeholder">Select a test case from the sidebar to view its details.</div>';
      return;
    }
    var t = tests.find(function(x) { return x.id === selectedId; });
    if (!t) {
      detailEl.innerHTML = '<div class="placeholder">Test not found.</div>';
      return;
    }
    var done = !!doneMap[t.id];
    var hasSeverity = isFailure(t.status) && t.bugSeverity;
    var rowNum = t.rowNum ? '<span class="row-num" title="CSV row ' + t.rowNum + '">Row ' + t.rowNum + '</span>' : '';
    detailEl.innerHTML = '<div class="detail-inner">'
      + '<div class="detail-header">'
      +   '<div class="detail-head-left">'
      +     '<div class="breadcrumb">' + rowNum + '<span class="bc-id">' + esc(t.id) + '</span>'
      +       (t.module ? '<span class="bc-sep">\xB7</span><span>' + esc(t.module) + '</span>' : '')
      +       (t.feature && !isEmpty(t.feature) ? '<span class="bc-sep">\xB7</span><span>' + esc(t.feature) + '</span>' : '')
      +     '</div>'
      +     '<h2 class="detail-title">' + esc(t.title) + '</h2>'
      +   '</div>'
      +   '<div class="detail-head-right">'
      +     '<span class="badge-stack">'
      +       '<span class="badge badge-' + statusClass(t.status) + '">' + esc(t.status) + '</span>'
      +       (hasSeverity ? '<span class="badge badge-' + esc(t.bugSeverity) + '">' + esc(t.bugSeverity) + '</span>' : '')
      +     '</span>'
      +     '<label class="done-toggle' + (done ? ' on' : '') + '">'
      +       '<input type="checkbox" id="done-cb"' + (done ? ' checked' : '') + '>'
      +       '<span class="done-box">' + (done ? '\u2713' : '') + '</span>'
      +       '<span class="done-label">' + (done ? 'Done' : 'Mark as done') + '</span>'
      +     '</label>'
      +   '</div>'
      + '</div>'
      + '<div class="detail-cols">'
      +   '<div class="detail-col detail-col-left">'
      +     renderField('Pre-conditions', t.preConditions)
      +     renderField('Test Data', t.testData)
      +     renderSteps(t)
      +     renderField('Expected Result', t.expectedResult, { highlight: true })
      +     renderField('Downstream Check', t.downstreamCheck)
      +     renderField('Edge Case', t.edgeCase)
      +   '</div>'
      +   '<div class="detail-col detail-col-right">'
      +     renderFindings(t)
      +   '</div>'
      + '</div>'
      + '</div>';

    var cb = document.getElementById('done-cb');
    if (cb) {
      cb.addEventListener('change', function() {
        if (cb.checked) doneMap[t.id] = Date.now();
        else delete doneMap[t.id];
        saveDone();
        renderSidebar();
        renderDetail();
        renderProgress();
      });
    }
  }

  function renderProgress() {
    var total = tests.length;
    var done = tests.filter(function(t) { return doneMap[t.id]; }).length;
    progressTextEl.textContent = done + ' / ' + total + ' done';
    progressFillEl.style.width = total > 0 ? ((done / total) * 100) + '%' : '0%';
  }

  function selectTest(id) {
    selectedId = id;
    history.replaceState(null, '', '#' + encodeURIComponent(id));
    renderSidebar();
    renderDetail();
    if (detailEl) detailEl.scrollTop = 0;
    if (window.matchMedia('(max-width: 768px)').matches) {
      // Scroll the page up so the detail is visible on mobile
      window.scrollTo({ top: detailEl.offsetTop - 8, behavior: 'smooth' });
    }
  }

  // Event wiring
  searchInput.addEventListener('input', function(e) {
    search = e.target.value;
    renderSidebar();
  });
  filterSelect.addEventListener('change', function(e) {
    filter = e.target.value;
    renderSidebar();
  });

  // Lightbox
  var lightbox = document.getElementById('lightbox');
  var lightboxImg = document.getElementById('lightbox-img');
  var lightboxCaption = document.getElementById('lightbox-caption');
  document.addEventListener('click', function(e) {
    var ss = e.target.closest && e.target.closest('.ss');
    if (ss) {
      lightboxImg.src = ss.getAttribute('data-src');
      var fig = ss.getAttribute('data-fig');
      var name = ss.getAttribute('data-name');
      lightboxCaption.textContent = fig + ' \u2014 ' + name;
      lightbox.classList.add('open');
      return;
    }
    if (e.target === lightbox || (e.target.closest && e.target.closest('#lightbox-close'))) {
      lightbox.classList.remove('open');
      lightboxImg.src = '';
    }
  });
  document.addEventListener('keydown', function(e) {
    if (e.key === 'Escape' && lightbox.classList.contains('open')) {
      lightbox.classList.remove('open');
      lightboxImg.src = '';
    }
    // Quick nav with j/k or arrow keys (when not typing)
    var typing = document.activeElement && (document.activeElement.tagName === 'INPUT' || document.activeElement.tagName === 'TEXTAREA');
    if (typing) return;
    var visible = getVisibleTests();
    if (visible.length === 0) return;
    var idx = visible.findIndex(function(t) { return t.id === selectedId; });
    if (e.key === 'j' || e.key === 'ArrowDown') {
      e.preventDefault();
      selectTest(visible[Math.min(idx + 1, visible.length - 1)].id);
    } else if (e.key === 'k' || e.key === 'ArrowUp') {
      e.preventDefault();
      selectTest(visible[Math.max(idx - 1, 0)].id);
    } else if (e.key === 'd') {
      // Toggle done with 'd' key
      var t = tests.find(function(x) { return x.id === selectedId; });
      if (!t) return;
      if (doneMap[t.id]) delete doneMap[t.id];
      else doneMap[t.id] = Date.now();
      saveDone();
      renderSidebar();
      renderDetail();
      renderProgress();
    }
  });

  // Init from URL hash
  var hash = location.hash.replace(/^#/, '');
  if (hash) {
    try {
      var decoded = decodeURIComponent(hash);
      if (tests.find(function(t) { return t.id === decoded; })) selectedId = decoded;
    } catch (e) {}
  }
  if (!selectedId && tests.length > 0) selectedId = tests[0].id;

  renderSidebar();
  renderDetail();
  renderProgress();
})();
<\/script>
</body>
</html>`;
      let at = new Blob([Ee], {
        type: "text/html;charset=utf-8",
      });
      let He = URL.createObjectURL(at);
      let Ne = document.createElement("a");
      Ne.href = He;
      Ne.download = `openmaison-uat-report-${I === "focused" && h ? "focused-" : ""}${new Date().toISOString().split("T")[0]}.html`;
      document.body.appendChild(Ne);
      Ne.click();
      document.body.removeChild(Ne);
      setTimeout(() => URL.revokeObjectURL(He), 1000);
      C(false);
    } catch (L) {
      console.error("Export error:", L);
      alert("Export failed: " + L.message);
    }
  };
  let We = () => {
    try {
      let L = I === "focused" && h ? e.filter((Ee) => h.has(Ee.__id)) : e;
      let R = (e[0] && e[0].__testerCol) || "Tester";
      let J = L.map((Ee, at) => {
        let He = a[Ee.__id] || {};
        let Ne = (He.screenshots || [])
          .map((Ba, xr) => `${Ee.ID || `TC-${at + 1}`}_${xr + 1}_${Ba.name}`)
          .join("; ");
        let _e = (Ee.__steps || []).map((Ba, xr) => {
          let vi = (He.stepChecks || {})[xr] ? "[✓]" : "[ ]";
          let mn = (He.stepNotes || {})[xr] || "";
          return `${vi} Step ${xr + 1}${mn ? ": " + mn : ""}`;
        }).join(`
`);
        let { __id: Ae, __steps: hr, __testerCol: Te, __rowNum: wa, ...gr } = Ee;
        return {
          ...gr,
          [R]: He.testedBy || gr[R] || "",
          "Pass/Fail": He.status && He.status !== "Not Tested" ? He.status : "",
          "Tester Notes": He.notes || "",
          "Bug Severity (P0/ P1 / P2)": He.bugSeverity || "",
          "Other Observations": He.otherObservations || "",
          Recordings: (He.recordings || []).map((Ba) => Ba.url).join("; "),
          "Step Notes": _e,
          Screenshots: Ne,
        };
      });
      let Z = Papa.unparse(J);
      let le = new Blob([Z], {
        type: "text/csv;charset=utf-8",
      });
      let ke = URL.createObjectURL(le);
      let Ge = document.createElement("a");
      Ge.href = ke;
      Ge.download = `openmaison-uat-findings-${I === "focused" && h ? "focused-" : ""}${new Date().toISOString().split("T")[0]}.csv`;
      document.body.appendChild(Ge);
      Ge.click();
      document.body.removeChild(Ge);
      setTimeout(() => URL.revokeObjectURL(ke), 1000);
      L.forEach((Ee, at) => {
        let He = a[Ee.__id];
        if (He?.screenshots) {
          He.screenshots.forEach((Ne, _e) => {
            let Ae = document.createElement("a");
            Ae.href = Ne.data;
            Ae.download = `${Ee.ID || `TC-${at + 1}`}_${_e + 1}_${Ne.name}`;
            document.body.appendChild(Ae);
            Ae.click();
            document.body.removeChild(Ae);
          });
        }
      });
      C(false);
    } catch (L) {
      console.error("CSV export error:", L);
      alert("CSV export failed: " + L.message);
    }
  };
  let St = e.filter((L) => {
    if (h && !h.has(L.__id)) {
      return false;
    }
    let R = a[L.__id]?.status || "Not Tested";
    if (c !== "All" && R !== c) {
      return false;
    }
    if (!u) {
      return true;
    }
    let J = u.toLowerCase();
    return (
      (L.ID || "").toLowerCase().includes(J) ||
      (L.Title || "").toLowerCase().includes(J) ||
      (L.Module || "").toLowerCase().includes(J) ||
      (L.Feature || "").toLowerCase().includes(J)
    );
  });
  let q = e[o];
  let oe = q ? a[q.__id] || makeFinding() : null;
  let $t = STATUS_OPTIONS.reduce((L, R) => {
    L[R.value] = e.filter((J) => (a[J.__id]?.status || "Not Tested") === R.value).length;
    return L;
  }, {});
  let Qe = e.length - $t["Not Tested"];
  useEffect(() => {
    if (xe.current) {
      xe.current.scrollTop = 0;
    }
    F(false);
    E(null);
    O(null);
    pe("");
  }, [o]);
  if (!g) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-gray-950">
        <div className="text-gray-400">Loading...</div>
      </div>
    );
  }
  if (e.length === 0 || A) {
    return (
      <CsvUploadScreen
        onLoad={async (L, R) => {
          let J = await $(L, R);
          if (J?.success) {
            j(false);
          }
          return J;
        }}
        fileInputRef={Ce}
        hasExistingData={e.length > 0}
        onBack={() => j(false)}
        existingTesters={m}
      />
    );
  }
  let ya = getStatusConfig(oe?.status);
  let Ht = q.__steps || [];
  let xi = (L) => {
    let R = (oe.stepChecks || {})[L];
    if (R === "done" || R === true) {
      return "done";
    } else if (R === "blocked") {
      return "blocked";
    } else {
      return "none";
    }
  };
  let Kg = Ht.filter((L, R) => xi(R) === "done").length;
  let _c = Ht.filter((L, R) => xi(R) === "blocked").length;
  return (
    <div className="app-vh flex bg-gray-950 overflow-hidden text-gray-100 relative">
      <style>{`
        ::-webkit-scrollbar { width: 10px; height: 10px; }
        ::-webkit-scrollbar-track { background: #0a0a0f; }
        ::-webkit-scrollbar-thumb { background: #2a2a35; border-radius: 5px; border: 2px solid #0a0a0f; }
        ::-webkit-scrollbar-thumb:hover { background: #3a3a48; }
        ::-webkit-scrollbar-corner { background: #0a0a0f; }
        * { scrollbar-color: #2a2a35 #0a0a0f; scrollbar-width: thin; }
        .step-btn-preview { opacity: 0.6; transition: opacity 0.15s; }
        .step-btn:hover .step-btn-preview { opacity: 1; }
        .step-row-pencil { opacity: 0; transition: opacity 0.15s; }
        .step-row:hover .step-row-pencil { opacity: 1; }
        select.dark-select {
          appearance: none;
          -webkit-appearance: none;
          -moz-appearance: none;
          background-image: url("data:image/svg+xml;charset=utf-8,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 24 24' fill='none' stroke='%239ca3af' stroke-width='2.5' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpolyline points='6 9 12 15 18 9'%3E%3C/polyline%3E%3C/svg%3E");
          background-repeat: no-repeat;
          background-position: right 0.75rem center;
          background-size: 12px;
          padding-right: 2.25rem !important;
        }
        select.dark-select::-ms-expand { display: none; }
        /* Sidebar \u2014 mobile: overlay from top, desktop: side panel */
        .sidebar-panel { width: 0; height: 100%; }
        .sidebar-panel.sidebar-open { width: 100%; position: absolute; top: 0; left: 0; z-index: 40; height: 100%; border-bottom: 1px solid rgb(31 41 55); }
        @media (min-width: 768px) {
          .sidebar-panel { position: relative !important; height: 100% !important; }
          .sidebar-panel.sidebar-open { width: 20rem; }
        }
      `}</style>
      <div
        className={`${l ? "sidebar-open" : ""} sidebar-panel transition-all duration-200 bg-gray-900 border-r border-gray-800 flex flex-col overflow-hidden flex-shrink-0`}
      >
        <div className="p-4 border-b border-gray-800">
          <div className="flex items-center justify-between mb-3">
            <div className="flex items-center gap-2">
              <button
                onClick={() => i(false)}
                className="p-1 hover:bg-gray-800 rounded-md"
                title="Collapse sidebar"
              >
                <PanelLeftClose className="w-4 h-4 text-gray-400" />
              </button>
              <h2 className="font-bold text-gray-100">Test Cases</h2>
              <span
                className={`text-[9px] font-bold px-1.5 py-0.5 rounded-sm border ${EDITION === "Pro" ? "bg-emerald-900/40 text-emerald-300 border-emerald-700" : "bg-gray-800 text-gray-500 border-gray-700"}`}
              >
                {EDITION}
              </span>
            </div>
            <span className="text-xs text-gray-400">
              {Qe} / {e.length} done
            </span>
          </div>
          <div className="w-full bg-gray-800 rounded-full h-1.5 mb-3">
            <div
              className="bg-indigo-500 h-1.5 rounded-full transition-all"
              style={{
                width: `${(Qe / e.length) * 100}%`,
              }}
            />
          </div>
          {B ? (
            <div className="relative">
              <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-gray-500" />
              <input
                ref={fe}
                type="text"
                placeholder="Search..."
                value={u}
                onChange={(L) => d(L.target.value)}
                onKeyDown={(L) => {
                  if (L.key === "Escape") {
                    d("");
                    ne(false);
                  }
                }}
                className="w-full pl-9 pr-8 py-2 text-sm bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
              />
              <button
                onClick={() => {
                  d("");
                  ne(false);
                }}
                className="absolute right-2 top-1/2 -translate-y-1/2 p-1 text-gray-500 hover:text-gray-300 rounded"
                title="Close search"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          ) : (
            <div className="flex items-center gap-2">
              <button
                onClick={() => {
                  ne(true);
                  setTimeout(() => fe.current?.focus(), 0);
                }}
                className="flex-shrink-0 flex items-center justify-center bg-gray-950 border border-gray-800 text-gray-400 hover:text-indigo-300 hover:border-indigo-600 hover:bg-gray-700 rounded-md transition-colors"
                style={{
                  height: "38px",
                  width: "38px",
                }}
                title="Search test cases"
              >
                <Search className="w-4 h-4" />
              </button>
              <button
                onClick={() => S(true)}
                className={`flex-shrink-0 flex items-center justify-center border rounded-md transition-colors ${h ? "bg-indigo-600 border-indigo-600 text-gray-950 hover:bg-indigo-500" : "bg-gray-800 border-gray-700 text-gray-400 hover:text-indigo-300 hover:border-indigo-600 hover:bg-gray-700"}`}
                style={{
                  height: "38px",
                  width: "38px",
                }}
                title={h ? `Focus filter active (${h.size} tests)` : "Focus on a subset of tests"}
              >
                <Filter className="w-4 h-4" />
              </button>
              <select
                value={c}
                onChange={(L) => p(L.target.value)}
                className="dark-select flex-1 min-w-0 px-3 text-sm bg-gray-950 border border-gray-800 text-gray-100 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500"
                style={{
                  height: "38px",
                }}
              >
                <option value="All">All Statuses ({e.length})</option>
                {STATUS_OPTIONS.map((L) => (
                  <option value={L.value} key={L.value}>
                    {L.value} ({$t[L.value]})
                  </option>
                ))}
              </select>
            </div>
          )}
          {h && (
            <div className="mt-2 flex items-center gap-2 px-3 py-1.5 bg-indigo-950/40 border border-indigo-800/50 rounded-sm text-xs">
              <Filter className="w-3 h-3 text-indigo-400 flex-shrink-0" />
              <span className="text-indigo-200">
                Focused: {h.size} of {e.length}
              </span>
              <button
                onClick={() => b(null)}
                className="ml-auto text-indigo-400 hover:text-indigo-200 transition-colors"
                title="Clear focus filter"
              >
                <X className="w-3 h-3" />
              </button>
            </div>
          )}
        </div>
        <div className="flex-1 overflow-y-auto">
          {St.map((L) => {
            let R = e.indexOf(L);
            let J = a[L.__id] || {};
            let Z = getStatusConfig(J.status);
            let le = R === o;
            return (
              <button
                onClick={() => {
                  s(R);
                  if (window.matchMedia("(max-width: 767px)").matches) {
                    i(false);
                  }
                }}
                className={`w-full text-left px-4 py-3 border-b border-gray-800 hover:bg-gray-800 transition-colors ${le ? "bg-indigo-950/50 border-l-4 border-l-indigo-500" : "border-l-4 border-l-transparent"}`}
                key={L.__id}
              >
                <div className="flex items-start gap-2">
                  <div className={`w-2 h-2 rounded-full mt-1.5 flex-shrink-0 ${Z.dot}`} />
                  <div className="flex-1 min-w-0">
                    <div className="flex items-center gap-2 mb-0.5">
                      <span className="text-xs font-mono text-gray-400 whitespace-nowrap flex-shrink-0">
                        {L.ID}
                      </span>
                      {L.Module && <span className="text-xs text-gray-500 truncate">{L.Module}</span>}
                    </div>
                    <div
                      className={`text-sm truncate ${le ? "font-semibold text-indigo-300" : "text-gray-200"}`}
                    >
                      {L.Title || "Untitled"}
                    </div>
                    {!isEmptyValue(L.Feature) && (
                      <div className="mt-1">
                        <span className="inline-block text-[10px] font-medium px-1.5 py-0.5 bg-gray-800 text-gray-400 border border-gray-700 rounded-sm">
                          {L.Feature}
                        </span>
                      </div>
                    )}
                  </div>
                </div>
              </button>
            );
          })}
          {St.length === 0 && (
            <div className="p-6 text-center text-sm text-gray-500">No matching test cases</div>
          )}
        </div>
        {(me || he > STORAGE_LIMIT_BYTES * STORAGE_WARN_AT) && (
          <div
            className={`p-3 border-t text-xs ${me ? "bg-red-950/40 border-red-800 text-red-300" : "bg-amber-950/40 border-amber-800 text-amber-300"}`}
          >
            <div className="flex items-start gap-2">
              <CircleAlert className="w-3.5 h-3.5 flex-shrink-0 mt-0.5" />
              <div className="min-w-0">
                {me ? (
                  <Fragment>
                    <strong>Save failed:</strong> {me}
                  </Fragment>
                ) : (
                  <Fragment>
                    <strong>Storage {Math.round((he / STORAGE_LIMIT_BYTES) * 100)}% full</strong>
                    <div className="mt-0.5 opacity-90">
                      {(he / 1024 / 1024).toFixed(2)} MB used. Export & remove screenshots if you can.
                    </div>
                  </Fragment>
                )}
              </div>
            </div>
          </div>
        )}
        {m.length > 0 && (
          <div className="p-3 border-t border-gray-800 text-xs text-gray-400">
            <Users className="w-3 h-3 inline mr-1" />
            {m.length} tester{m.length !== 1 ? "s" : ""}: {m.join(", ")}
          </div>
        )}
      </div>
      <div className="flex-1 flex flex-col min-w-0">
        <div className="bg-gray-900 border-b border-gray-800 flex-shrink-0">
          <div className="px-3 sm:px-4 py-2 sm:py-3 flex items-center gap-2 sm:gap-3">
            {!l && (
              <button
                onClick={() => i(true)}
                className="p-2 hover:bg-gray-800 rounded-md flex-shrink-0"
                title="Show test cases"
              >
                <PanelLeftOpen className="w-5 h-5 text-gray-300" />
              </button>
            )}
            <div className="flex-1 min-w-0 hidden md:flex items-center gap-3">
              <span className="text-xs font-mono bg-indigo-950/60 text-indigo-300 px-2 py-1 rounded border border-indigo-800 flex-shrink-0">
                {q.ID}
              </span>
              <div className="min-w-0 flex-1">
                <div className="text-base font-semibold text-gray-100 truncate">{q.Title || "Untitled"}</div>
                {q.Module && <div className="text-xs text-gray-400 truncate">{q.Module}</div>}
              </div>
              <span
                className={`hidden lg:inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-semibold border flex-shrink-0 ${ya.color}`}
              >
                <ya.icon className="w-3.5 h-3.5" />
                {oe.status}
              </span>
            </div>
            <div className="flex-1 text-center md:hidden">
              <span className="text-xs text-gray-400">
                {o + 1} / {e.length}
              </span>
            </div>
            <div className="flex items-center gap-1 sm:gap-2 flex-shrink-0">
              <span className="text-xs text-gray-500 hidden lg:inline">
                {o + 1} / {e.length}
              </span>
              <button
                onClick={() => s(Math.max(0, o - 1))}
                disabled={o === 0}
                className="p-2 text-gray-300 hover:bg-gray-800 rounded-md disabled:opacity-30 disabled:cursor-not-allowed"
              >
                <ChevronLeft className="w-5 h-5" />
              </button>
              <button
                onClick={() => s(Math.min(e.length - 1, o + 1))}
                disabled={o === e.length - 1}
                className="p-2 text-gray-300 hover:bg-gray-800 rounded-md disabled:opacity-30 disabled:cursor-not-allowed"
              >
                <ChevronRight className="w-5 h-5" />
              </button>
              <div className="w-px h-6 bg-gray-700 mx-0.5 sm:mx-1" />
              <HoverHint label="Back to upload screen">
                <button
                  onClick={() => j(true)}
                  className="p-2 text-gray-300 hover:bg-gray-800 hover:text-indigo-400 rounded-md transition-colors"
                >
                  <Home className="w-5 h-5" />
                </button>
              </HoverHint>
              <HoverHint label="Reset all data">
                <button
                  onClick={() => W(true)}
                  className="p-2 text-gray-300 hover:bg-red-950 hover:text-red-400 rounded-md transition-colors"
                >
                  <RotateCcw className="w-5 h-5" />
                </button>
              </HoverHint>
              <div className="w-px h-6 bg-gray-700 mx-0.5 sm:mx-1" />
              <div className="relative">
                <button
                  onClick={() => C(!k)}
                  className="flex items-center gap-1.5 sm:gap-2 px-2.5 sm:px-3 py-2 bg-indigo-600 text-gray-950 text-sm font-medium rounded-md hover:bg-indigo-500"
                >
                  <Upload className="w-4 h-4" />
                  <span className="hidden sm:inline">Export</span>
                </button>
                {k && (
                  <Fragment>
                    <div className="fixed inset-0 z-10" onClick={() => C(false)} />
                    <div className="absolute right-0 top-full mt-1 bg-gray-950 border border-gray-800 rounded-md shadow-xl z-20 w-64">
                      {h && (
                        <div className="px-3 py-2 border-b border-gray-700">
                          <div className="text-[10px] font-semibold text-gray-400 mb-1.5">
                            Scope
                          </div>
                          <div className="inline-flex w-full border border-gray-700 rounded-sm overflow-hidden">
                            <button
                              onClick={() => x("focused")}
                              className={`flex-1 px-2 py-1 text-xs transition-colors ${I === "focused" ? "bg-indigo-600 text-gray-950" : "bg-gray-900 text-gray-400 hover:text-gray-200 hover:bg-gray-700"}`}
                            >
                              Focused ({h.size})
                            </button>
                            <button
                              onClick={() => x("all")}
                              className={`flex-1 px-2 py-1 text-xs transition-colors border-l border-gray-700 ${I === "all" ? "bg-indigo-600 text-gray-950" : "bg-gray-900 text-gray-400 hover:text-gray-200 hover:bg-gray-700"}`}
                            >
                              All ({e.length})
                            </button>
                          </div>
                        </div>
                      )}
                      <button
                        onClick={Le}
                        className="w-full text-left px-4 py-2.5 text-sm text-gray-100 hover:bg-gray-700 flex items-center gap-2"
                      >
                        <FileText className="w-4 h-4 text-indigo-400" />
                        <div>
                          <div className="font-medium">HTML Report</div>
                          <div className="text-xs text-gray-400">With embedded screenshots</div>
                        </div>
                      </button>
                      <button
                        onClick={We}
                        className="w-full text-left px-4 py-2.5 text-sm text-gray-100 hover:bg-gray-700 flex items-center gap-2 border-t border-gray-700"
                      >
                        <FileUp className="w-4 h-4 text-indigo-400" />
                        <div>
                          <div className="font-medium">CSV + Screenshots</div>
                          <div className="text-xs text-gray-400">Findings CSV + image files</div>
                        </div>
                      </button>
                    </div>
                  </Fragment>
                )}
              </div>
            </div>
          </div>
          <div className="md:hidden px-3 pb-2.5 pt-0 flex items-center gap-2">
            <span className="text-xs font-mono bg-indigo-950/60 text-indigo-300 px-2 py-0.5 rounded border border-indigo-800 flex-shrink-0">
              {q.ID}
            </span>
            <div className="min-w-0 flex-1">
              <div className="text-sm font-semibold text-gray-100 truncate">{q.Title || "Untitled"}</div>
              {q.Module && <div className="text-[11px] text-gray-400 truncate">{q.Module}</div>}
            </div>
            <span
              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold border flex-shrink-0 ${ya.color}`}
            >
              <ya.icon className="w-3 h-3" />
              <span className="hidden xs:inline">{oe.status}</span>
            </span>
          </div>
        </div>
        <div ref={xe} className="flex-1 overflow-hidden">
          <style>{`
            @media (min-width: 1200px) {
              .split-container { flex-direction: row !important; overflow: hidden !important; }
              .split-column { overflow-y: auto !important; }
            }
          `}</style>
          <div className="split-container h-full flex flex-col gap-3 p-3 overflow-y-auto">
            <div className="split-column flex-1 min-w-0">
              <div className="bg-gray-900 rounded-lg border border-gray-800 shadow-sm overflow-hidden">
                <div
                  className="px-5 border-b border-gray-800 sticky top-0 z-10 flex items-center"
                  style={{
                    backgroundColor: SURFACE_DARK,
                    height: "52px",
                  }}
                >
                  <h2 className="font-bold text-gray-100">Details & Steps</h2>
                </div>
                <div className="p-5 space-y-4">
                  {(!isEmptyValue(q.Feature) || !isEmptyValue(q["Pre-conditions"])) && (
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                      {!isEmptyValue(q.Feature) && <InfoField label="Feature" value={q.Feature} />}
                      {!isEmptyValue(q["Pre-conditions"]) && (
                        <InfoField label="Pre-conditions" value={q["Pre-conditions"]} />
                      )}
                    </div>
                  )}
                  {!isEmptyValue(q["Test Data"]) && <InfoField label="Test Data" value={q["Test Data"]} />}
                  {Ht.length === 0 && q.Steps && (
                    <InfoField label="Steps (raw, parser found no steps)" value={q.Steps} />
                  )}
                  {Ht.length === 0 && !q.Steps && (
                    <div className="text-center py-3">
                      <button
                        onClick={() => {
                          N();
                          F(true);
                        }}
                        className="inline-flex items-center gap-2 px-3 py-1.5 border border-dashed border-gray-700 text-gray-400 hover:border-indigo-500 hover:text-indigo-300 hover:bg-indigo-950/20 rounded-md text-sm transition-colors"
                      >
                        <Plus className="w-4 h-4" /> Start a checklist
                      </button>
                    </div>
                  )}
                  {Ht.length > 0 && (
                    <div>
                      <div className="flex items-center justify-between mb-2">
                        <div className="text-xs font-medium text-gray-400">
                          Steps Checklist
                        </div>
                        <div className="flex items-center gap-2">
                          <div className="text-xs text-gray-400">
                            {Kg} done{_c > 0 ? <span className="text-red-400"> · {_c} blocked</span> : null} ·{" "}
                            {Ht.length} total
                          </div>
                          <button
                            onClick={() => F(!V)}
                            className={`flex items-center gap-1 px-2 py-0.5 rounded text-xs font-medium border transition-colors ${V ? "bg-indigo-600 border-indigo-600 text-gray-950" : "border-gray-700 text-gray-400 hover:text-indigo-300 hover:border-indigo-700"}`}
                            title={V ? "Done editing" : "Edit steps"}
                          >
                            {V ? (
                              <Fragment>
                                <Check className="w-3 h-3" />
                                Done
                              </Fragment>
                            ) : (
                              <Fragment>
                                <Settings2 className="w-3 h-3" />
                                Edit
                              </Fragment>
                            )}
                          </button>
                        </div>
                      </div>
                      <div className="space-y-1.5">
                        {Ht.map((L, R) => {
                          let J = xi(R);
                          let Z = J === "done";
                          let le = J === "blocked";
                          let ke = (oe.stepNotes || {})[R] || "";
                          let Ge = (oe.stepNoteOpen || {})[R];
                          let Ee = Ge || ke.length > 0;
                          return (
                            <div
                              draggable={V}
                              onDragStart={
                                V
                                  ? (Ne) => {
                                      E(R);
                                      Ne.dataTransfer.effectAllowed = "move";
                                      try {
                                        Ne.dataTransfer.setData("text/plain", String(R));
                                      } catch {}
                                    }
                                  : undefined
                              }
                              onDragOver={
                                V
                                  ? (Ne) => {
                                      Ne.preventDefault();
                                      Ne.dataTransfer.dropEffect = "move";
                                      if (D !== R) {
                                        O(R);
                                      }
                                    }
                                  : undefined
                              }
                              onDragLeave={
                                V
                                  ? () => {
                                      if (D === R) {
                                        O(null);
                                      }
                                    }
                                  : undefined
                              }
                              onDrop={
                                V
                                  ? (Ne) => {
                                      Ne.preventDefault();
                                      if (se != null && se !== R) {
                                        Q(se, R);
                                      }
                                      E(null);
                                      O(null);
                                    }
                                  : undefined
                              }
                              onDragEnd={
                                V
                                  ? () => {
                                      E(null);
                                      O(null);
                                    }
                                  : undefined
                              }
                              className={`step-row border rounded-md px-3 py-2 transition-colors ${Z ? "bg-green-950/40 border-green-800" : le ? "bg-red-950/40 border-red-800" : "border-gray-700"} ${V ? "cursor-move" : ""} ${se === R ? "opacity-40" : ""} ${D === R && se !== R ? "ring-2 ring-indigo-500" : ""}`}
                              style={
                                !Z && !le
                                  ? {
                                      backgroundColor: SURFACE_DARK,
                                    }
                                  : {}
                              }
                              key={R}
                            >
                              <div className="flex items-start gap-2">
                                {V && <GripVertical className="w-4 h-4 text-gray-500 flex-shrink-0 mt-1" />}
                                <span className="font-bold text-indigo-400 flex-shrink-0 text-sm leading-relaxed">
                                  {R + 1}.
                                </span>
                                <div className="flex-1 min-w-0">
                                  {V ? (
                                    <textarea
                                      value={L}
                                      onChange={(Ne) => de(R, Ne.target.value)}
                                      placeholder="Step description..."
                                      rows={1}
                                      className="w-full px-2 py-1 text-sm bg-gray-900 border border-gray-800 text-gray-100 placeholder-gray-500 rounded focus:outline-none focus:ring-1 focus:ring-indigo-400 focus:border-indigo-400 resize-y"
                                      onMouseDown={(Ne) => Ne.stopPropagation()}
                                    />
                                  ) : (
                                    <Fragment>
                                      <div className="flex items-start gap-2">
                                        <span
                                          className={`text-sm whitespace-pre-wrap flex-1 leading-relaxed ${Z ? "text-gray-400" : le ? "text-red-200" : "text-gray-100"}`}
                                        >
                                          {normalizePath(L)}
                                        </span>
                                        {!Ee && (
                                          <button
                                            onClick={() =>
                                              H(q.__id, "stepNoteOpen", {
                                                ...(oe.stepNoteOpen || {}),
                                                [R]: true,
                                              })
                                            }
                                            className="step-row-pencil flex-shrink-0 p-1 text-gray-500 hover:text-indigo-400 hover:bg-gray-800 rounded transition-colors"
                                            title="Add note"
                                          >
                                            <Pencil className="w-3.5 h-3.5" />
                                          </button>
                                        )}
                                      </div>
                                      {Ee && (
                                        <div className="relative mt-1.5">
                                          <textarea
                                            value={ke}
                                            onChange={(Ne) => K(q.__id, R, Ne.target.value)}
                                            placeholder="Notes for this step..."
                                            rows={1}
                                            autoFocus={Ge && !ke}
                                            className="w-full px-2 py-1 pr-7 text-sm bg-gray-900 border border-gray-800 text-gray-100 placeholder-gray-500 rounded focus:outline-none focus:ring-1 focus:ring-indigo-400 focus:border-indigo-400 resize-y"
                                          />
                                          {!ke && (
                                            <button
                                              onClick={() =>
                                                H(q.__id, "stepNoteOpen", {
                                                  ...(oe.stepNoteOpen || {}),
                                                  [R]: false,
                                                })
                                              }
                                              className="absolute top-1 right-1 p-0.5 text-gray-500 hover:text-gray-300 rounded"
                                              title="Hide note field"
                                            >
                                              <X className="w-3 h-3" />
                                            </button>
                                          )}
                                        </div>
                                      )}
                                    </Fragment>
                                  )}
                                </div>
                                {V ? (
                                  <button
                                    onClick={() => G(R)}
                                    className="flex-shrink-0 p-1.5 text-gray-500 hover:text-red-400 hover:bg-red-950/40 rounded transition-colors"
                                    title="Delete step"
                                  >
                                    <Trash2 className="w-4 h-4" />
                                  </button>
                                ) : (
                                  <div className="flex flex-col gap-1 flex-shrink-0 ml-1">
                                    <button
                                      onClick={() => te(q.__id, R)}
                                      className={`step-btn rounded-md border-2 flex items-center justify-center transition-all ${Z ? "bg-green-600 border-green-600 text-white hover:bg-green-500" : "border-gray-600 hover:border-green-500 hover:bg-green-950/40"}`}
                                      style={{
                                        width: "26px",
                                        height: "26px",
                                      }}
                                      title={Z ? "Click to uncheck" : "Mark as done"}
                                    >
                                      <CircleCheck
                                        className={`w-4 h-4 ${Z ? "" : "step-btn-preview text-green-500"}`}
                                      />
                                    </button>
                                    <button
                                      onClick={() => {
                                        r((Ne) => {
                                          let _e = Ne[q.__id] || makeFinding();
                                          let Ae = {
                                            ...(_e.stepChecks || {}),
                                          };
                                          if (le) {
                                            delete Ae[R];
                                          } else {
                                            Ae[R] = "blocked";
                                          }
                                          return {
                                            ...Ne,
                                            [q.__id]: {
                                              ..._e,
                                              stepChecks: Ae,
                                            },
                                          };
                                        });
                                      }}
                                      className={`step-btn rounded-md border-2 flex items-center justify-center transition-all ${le ? "bg-red-600 border-red-600 text-white hover:bg-red-500" : "border-gray-600 hover:border-red-500 hover:bg-red-950/40"}`}
                                      style={{
                                        width: "26px",
                                        height: "26px",
                                      }}
                                      title={le ? "Click to clear" : "Mark as unable to proceed"}
                                    >
                                      <X className={`w-4 h-4 ${le ? "" : "step-btn-preview text-red-500"}`} />
                                    </button>
                                  </div>
                                )}
                              </div>
                            </div>
                          );
                        })}
                        {V && (
                          <button
                            onClick={N}
                            className="w-full flex items-center justify-center gap-2 px-3 py-2 border-2 border-dashed border-gray-700 text-gray-400 hover:border-indigo-500 hover:text-indigo-300 hover:bg-indigo-950/20 rounded-md text-sm transition-colors"
                          >
                            <Plus className="w-4 h-4" /> Add step
                          </button>
                        )}
                      </div>
                    </div>
                  )}
                  {!isEmptyValue(q["Expected Result"]) && (
                    <div>
                      <div className="text-xs font-bold text-amber-400 mb-1.5 flex items-center gap-1.5">
                        <CircleCheck className="w-3.5 h-3.5" />
                        Expected Result
                      </div>
                      <div className="text-sm whitespace-pre-wrap bg-amber-950/30 border-l-4 border-amber-500 px-3 py-2 rounded text-amber-100">
                        {normalizePath(q["Expected Result"])}
                      </div>
                    </div>
                  )}
                  {!isEmptyValue(q["Downstream Check"]) && (
                    <InfoField label="Downstream Check" value={q["Downstream Check"]} />
                  )}
                  {!isEmptyValue(q["Edge Case"]) && <InfoField label="Edge Case" value={q["Edge Case"]} />}
                </div>
              </div>
            </div>
            <div className="split-column flex-1 min-w-0">
              <div className="bg-gray-900 rounded-lg border border-gray-800 shadow-sm overflow-hidden">
                <div
                  className="px-6 border-b border-gray-800 flex items-center"
                  style={{
                    backgroundColor: "rgb(20 24 35)",
                    height: "52px",
                  }}
                >
                  <h2 className="font-bold text-gray-100">Findings</h2>
                </div>
                <div className="p-5 space-y-4 divide-y divide-gray-800/60">
                  <div>
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Tester
                    </label>
                    {m.length > 0 ? (
                      <select
                        value={oe.testedBy}
                        onChange={(L) => P(q.__id, L.target.value)}
                        className="dark-select w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      >
                        <option value="">Select tester</option>
                        {m.map((L) => (
                          <option value={L} key={L}>
                            {L}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <input
                        type="text"
                        value={oe.testedBy}
                        onChange={(L) => P(q.__id, L.target.value)}
                        placeholder="Your name"
                        className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                      />
                    )}
                  </div>
                  <div className="pt-4">
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Tester Notes
                    </label>
                    <textarea
                      value={oe.notes}
                      onChange={(L) => H(q.__id, "notes", L.target.value)}
                      rows={4}
                      placeholder="Observations, summary of issues found, deviations from expected result..."
                      className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent resize-y"
                    />
                  </div>
                  <div className="pt-4">
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Other Observations
                    </label>
                    <textarea
                      value={oe.otherObservations}
                      onChange={(L) => H(q.__id, "otherObservations", L.target.value)}
                      rows={3}
                      placeholder="Anything else worth flagging, UX, performance, side effects..."
                      className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent resize-y"
                    />
                  </div>
                  <div className="pt-4">
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Recordings{" "}
                      {oe.recordings?.length > 0 && (
                        <span className="normal-case font-normal text-gray-500">
                          ({oe.recordings.length})
                        </span>
                      )}
                    </label>
                    <div className="flex gap-2">
                      <input
                        type="url"
                        value={ue}
                        onChange={(L) => pe(L.target.value)}
                        onKeyDown={(L) => {
                          if (L.key === "Enter") {
                            L.preventDefault();
                            let R = ue.trim();
                            if (!R) {
                              return;
                            }
                            let J = [
                              ...(oe.recordings || []),
                              {
                                url: R,
                              },
                            ];
                            H(q.__id, "recordings", J);
                            pe("");
                          }
                        }}
                        placeholder="Paste Loom / Drive / YouTube / Vimeo / video URL"
                        className="flex-1 px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent text-sm"
                      />
                      <button
                        type="button"
                        onClick={() => {
                          let L = ue.trim();
                          if (!L) {
                            return;
                          }
                          let R = [
                            ...(oe.recordings || []),
                            {
                              url: L,
                            },
                          ];
                          H(q.__id, "recordings", R);
                          pe("");
                        }}
                        disabled={!ue.trim()}
                        className="px-3 py-2 bg-indigo-600 text-gray-950 text-sm font-medium rounded-md hover:bg-indigo-500 disabled:bg-gray-700 disabled:text-gray-500 disabled:cursor-not-allowed"
                      >
                        Add
                      </button>
                    </div>
                    {oe.recordings?.length > 0 && (
                      <div className="mt-2 space-y-1.5">
                        {oe.recordings.map((L, R) => {
                          let Z = parseRecordingUrl(L.url)?.label || "Link";
                          return (
                            <div
                              className="flex items-center gap-2 px-2.5 py-1.5 bg-gray-800/60 border border-gray-700 rounded-sm group"
                              key={R}
                            >
                              <span className="text-[10px] font-semibold px-1.5 py-0.5 bg-gray-900 text-indigo-300 border border-gray-700 rounded-sm flex-shrink-0">
                                {Z}
                              </span>
                              <a
                                href={L.url}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="text-xs text-gray-300 hover:text-indigo-300 truncate flex-1 min-w-0"
                                title={L.url}
                              >
                                {L.url}
                              </a>
                              <button
                                type="button"
                                onClick={() => {
                                  let le = (oe.recordings || []).filter((ke, Ge) => Ge !== R);
                                  H(q.__id, "recordings", le);
                                }}
                                className="opacity-40 group-hover:opacity-100 hover:text-red-400 text-gray-400 text-sm leading-none flex-shrink-0 px-1"
                                aria-label="Remove recording"
                              >
                                ×
                              </button>
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                  <div className="pt-4">
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Screenshots{" "}
                      {oe.screenshots.length > 0 && (
                        <span className="normal-case font-normal text-gray-500">
                          ({oe.screenshots.length})
                        </span>
                      )}
                    </label>
                    <div
                      onClick={() => be.current?.click()}
                      onDragOver={(L) => {
                        L.preventDefault();
                        L.currentTarget.classList.add("border-indigo-500", "bg-indigo-950/30");
                      }}
                      onDragLeave={(L) => {
                        L.currentTarget.classList.remove("border-indigo-500", "bg-indigo-950/30");
                      }}
                      onDrop={(L) => {
                        L.preventDefault();
                        L.currentTarget.classList.remove("border-indigo-500", "bg-indigo-950/30");
                        if (L.dataTransfer.files.length > 0) {
                          z(q.__id, L.dataTransfer.files);
                        }
                      }}
                      className="border-2 border-dashed border-gray-700 rounded-md p-5 text-center cursor-pointer hover:border-indigo-500 hover:bg-indigo-950/20 transition-all"
                    >
                      <ImageIcon className="w-7 h-7 text-gray-500 mx-auto mb-1.5" />
                      <p className="text-sm text-gray-300">Click, drag, or paste screenshots</p>
                      <p className="text-xs text-gray-500 mt-0.5">💡 Tip: paste with Ctrl/Cmd+V</p>
                      <input
                        ref={be}
                        type="file"
                        accept="image/*"
                        multiple={true}
                        className="hidden"
                        onChange={(L) => {
                          if (L.target.files.length > 0) {
                            z(q.__id, L.target.files);
                          }
                          L.target.value = "";
                        }}
                      />
                    </div>
                    {oe.screenshots.length > 0 && (
                      <div className="grid grid-cols-2 gap-3 mt-3">
                        {oe.screenshots.map((L, R) => (
                          <div
                            className="relative group border border-gray-700 rounded-md overflow-hidden bg-gray-800"
                            key={R}
                          >
                            <div className="absolute top-2 left-2 z-10 bg-indigo-600 text-gray-950 text-xs font-bold px-2 py-0.5 rounded shadow-md">
                              Fig. {R + 1}
                            </div>
                            <img src={L.data} alt={L.name} className="w-full h-32 object-cover" />
                            <div className="absolute inset-0 bg-black/0 group-hover:bg-black/60 transition-colors flex items-center justify-center">
                              <button
                                onClick={() => re(q.__id, R)}
                                className="opacity-0 group-hover:opacity-100 bg-red-600 text-white p-2 rounded-full hover:bg-red-500 transition-all"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                            <div className="px-2 py-1 text-xs text-gray-400 truncate bg-gray-900 border-t border-gray-700">
                              {L.name}
                            </div>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                  <div className="pt-4">
                    <div className="flex items-center justify-between mb-1.5">
                      <label className="block text-xs font-medium text-gray-400">
                        Final Status
                      </label>
                      {oe.status && oe.status !== "Not Tested" && (
                        <button
                          onClick={() => H(q.__id, "status", "Not Tested")}
                          className="text-xs text-gray-500 hover:text-red-400 transition-colors flex items-center gap-1"
                          title="Clear status"
                        >
                          <X className="w-3 h-3" />
                          Clear
                        </button>
                      )}
                    </div>
                    <div className="grid grid-cols-2 gap-1.5">
                      {STATUS_OPTIONS.filter((L) => L.value !== "Not Tested").map((L) => {
                        let R = L.icon;
                        let J = oe.status === L.value;
                        return (
                          <button
                            onClick={() => H(q.__id, "status", L.value)}
                            className={`flex items-center justify-center gap-1 px-2 py-2 rounded-md text-xs font-medium border transition-all ${J ? L.color + " ring-2 ring-offset-1 ring-offset-gray-900 ring-indigo-400" : "bg-gray-800 text-gray-300 border-gray-700 hover:bg-gray-700"}`}
                            key={L.value}
                          >
                            <R className="w-3.5 h-3.5 flex-shrink-0" />
                            <span className="truncate">{L.value}</span>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                  {isFailureStatus(oe.status) && (
                    <div className="pt-4">
                      <div className="flex items-center justify-between mb-1.5">
                        <label className="block text-xs font-medium text-gray-400">
                          Bug Severity
                        </label>
                        {oe.bugSeverity && (
                          <button
                            onClick={() => H(q.__id, "bugSeverity", "")}
                            className="text-xs text-gray-500 hover:text-red-400 transition-colors flex items-center gap-1"
                            title="Clear severity"
                          >
                            <X className="w-3 h-3" />
                            Clear
                          </button>
                        )}
                      </div>
                      <div className="grid grid-cols-3 gap-1.5">
                        {[
                          {
                            value: "P0",
                            label: "P0 · Critical",
                            color: "bg-red-700 text-white border-red-600",
                          },
                          {
                            value: "P1",
                            label: "P1 · Major",
                            color: "bg-orange-700 text-white border-orange-600",
                          },
                          {
                            value: "P2",
                            label: "P2 · Minor",
                            color: "bg-yellow-700 text-white border-yellow-600",
                          },
                        ].map((L) => {
                          let R = oe.bugSeverity === L.value;
                          return (
                            <button
                              onClick={() => H(q.__id, "bugSeverity", L.value)}
                              className={`flex items-center justify-center px-2 py-2 rounded-md text-xs font-medium border transition-all ${R ? L.color + " ring-2 ring-offset-1 ring-offset-gray-900 ring-indigo-400" : "bg-gray-800 text-gray-300 border-gray-700 hover:bg-gray-700"}`}
                              key={L.value}
                            >
                              <span className="truncate">{L.label}</span>
                            </button>
                          );
                        })}
                      </div>
                    </div>
                  )}
                  <div className="flex justify-between pt-4">
                    <button
                      onClick={() => s(Math.max(0, o - 1))}
                      disabled={o === 0}
                      className="flex items-center gap-2 px-4 py-2 bg-gray-950 border border-gray-800 text-gray-200 rounded-md hover:bg-gray-700 disabled:opacity-30 disabled:cursor-not-allowed font-medium text-sm"
                    >
                      <ChevronLeft className="w-4 h-4" /> Previous
                    </button>
                    <button
                      onClick={() => s(Math.min(e.length - 1, o + 1))}
                      disabled={o === e.length - 1}
                      className="flex items-center gap-2 px-4 py-2 bg-indigo-600 text-gray-950 rounded-md hover:bg-indigo-500 disabled:opacity-30 disabled:cursor-not-allowed font-medium text-sm"
                    >
                      Next <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
      <FocusModeModal
        open={_}
        onClose={() => S(false)}
        testCases={e}
        currentFocusedIds={h}
        onApply={(L) => b(L)}
      />
      {M && (
        <div
          className="fixed top-0 left-0 right-0 bottom-0 flex items-center justify-center p-4"
          style={{
            zIndex: 99999,
            backgroundColor: "rgba(0,0,0,0.75)",
          }}
          onClick={() => W(false)}
        >
          <div
            className="bg-gray-900 rounded-lg shadow-2xl max-w-md w-full overflow-hidden border-2 border-red-700"
            onClick={(L) => L.stopPropagation()}
          >
            <div className="p-6">
              <div className="flex items-start gap-3 mb-4">
                <div className="flex-shrink-0 w-10 h-10 bg-red-950 rounded-full flex items-center justify-center border border-red-800">
                  <CircleAlert className="w-5 h-5 text-red-400" />
                </div>
                <div className="flex-1">
                  <h3 className="text-lg font-bold text-gray-100 mb-1">Reset all data?</h3>
                  <p className="text-sm text-gray-400">
                    This will permanently delete everything from your current session.
                  </p>
                </div>
              </div>
              <ul
                className="text-sm text-gray-300 space-y-1 mb-5"
                style={{
                  paddingLeft: "52px",
                }}
              >
                <li>• All {e.length} test cases</li>
                <li>• All findings, notes, and step checkboxes</li>
                <li>• All uploaded screenshots</li>
                <li>• Tester names ({m.length})</li>
              </ul>
              <div className="bg-amber-950/40 border border-amber-800 rounded-md p-3 text-sm text-amber-300 mb-5">
                <strong>This cannot be undone.</strong> Consider exporting your findings first if you want to
                keep them.
              </div>
              <div className="flex justify-between gap-2">
                <button
                  onClick={ce}
                  className="px-4 py-2 bg-red-600 text-white rounded-md hover:bg-red-500 font-medium text-sm"
                >
                  Yes, reset everything
                </button>
                <button
                  onClick={() => W(false)}
                  className="px-4 py-2 bg-gray-950 border border-gray-800 text-gray-200 rounded-md hover:bg-gray-700 font-medium text-sm"
                >
                  Cancel
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
function HoverHint({ label: e, children: t }) {
  let [a, r] = useState(false);
  return (
    <div className="relative inline-flex" onMouseEnter={() => r(true)} onMouseLeave={() => r(false)}>
      {t}
      {a && (
        <div className="absolute top-full left-1/2 -translate-x-1/2 mt-1.5 px-2 py-1 bg-black text-white text-xs rounded whitespace-nowrap pointer-events-none z-50 shadow-lg border border-gray-700">
          {e}
          <div className="absolute bottom-full left-1/2 -translate-x-1/2 w-0 h-0 border-l-4 border-r-4 border-b-4 border-transparent border-b-black" />
        </div>
      )}
    </div>
  );
}
function CsvUploadScreen({ onLoad: e, fileInputRef: t, hasExistingData: a, onBack: r, existingTesters: o }) {
  let [s, l] = useState("");
  let [i, u] = useState(o || []);
  let [d, c] = useState(null);
  let [p, h] = useState(false);
  let [b, _] = useState(false);
  let [S, I] = useState(null);
  let x = async () => {
    let m = false;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(CSV_GENERATION_PROMPT);
        m = true;
      }
    } catch (f) {
      console.warn("Clipboard API failed, falling back:", f);
    }
    if (!m) {
      try {
        let f = document.createElement("textarea");
        f.value = CSV_GENERATION_PROMPT;
        f.style.position = "fixed";
        f.style.opacity = "0";
        document.body.appendChild(f);
        f.focus();
        f.select();
        m = document.execCommand("copy");
        document.body.removeChild(f);
      } catch (f) {
        console.error("Fallback copy failed:", f);
      }
    }
    if (m) {
      h(true);
      setTimeout(() => h(false), 2500);
    } else {
      alert(
        "Could not copy automatically. The prompt has been logged to the browser console, open DevTools to grab it.",
      );
      console.log(`CSV_GENERATION_PROMPT:

${CSV_GENERATION_PROMPT}`);
    }
  };
  let g = () => {
    let m = s.trim();
    if (!m) {
      return;
    }
    let w = m
      .split(",")
      .map((T) => T.trim())
      .filter((T) => T.length > 0)
      .filter((T) => !i.includes(T));
    if (w.length > 0) {
      u([...i, ...w]);
    }
    l("");
  };
  let v = (m) => {
    u(i.filter((f) => f !== m));
  };
  let k = (m) => {
    c(m);
    I(null);
  };
  let C = async () => {
    if (!d || b) {
      return;
    }
    _(true);
    I(null);
    let m = await e(d, i);
    _(false);
    if (m?.error) {
      I(m.error);
    }
  };
  return (
    <div className="min-h-screen bg-gray-950 flex items-center justify-center p-6">
      <style>{`
        ::-webkit-scrollbar { width: 10px; height: 10px; }
        ::-webkit-scrollbar-track { background: #0a0a0f; }
        ::-webkit-scrollbar-thumb { background: #2a2a35; border-radius: 5px; border: 2px solid #0a0a0f; }
        ::-webkit-scrollbar-thumb:hover { background: #3a3a48; }
        ::-webkit-scrollbar-corner { background: #0a0a0f; }
        * { scrollbar-color: #2a2a35 #0a0a0f; scrollbar-width: thin; }
      `}</style>
      <div className="max-w-2xl w-full">
        <div className="text-center mb-8">
          <div className="inline-flex items-center justify-center w-16 h-16 bg-indigo-600 rounded-2xl mb-4 shadow-lg shadow-indigo-900/50">
            <FileText className="w-8 h-8 text-gray-950" />
          </div>
          <h1 className="text-3xl font-bold text-gray-100 mb-2">
            Test Case Report Compiler
            <span
              className={`ml-2 align-middle inline-block text-[10px] font-bold px-2 py-0.5 rounded-sm border ${EDITION === "Pro" ? "bg-emerald-900/40 text-emerald-300 border-emerald-700" : "bg-gray-800 text-gray-400 border-gray-700"}`}
            >
              {EDITION}
            </span>
          </h1>
        </div>
        {a && (
          <div className="bg-amber-950/40 border border-amber-800 rounded-lg p-3 mb-4 text-sm text-amber-300">
            <strong>Heads up:</strong> Uploading a new CSV will replace your current test cases and findings.
            Use the button below to return to your session.
          </div>
        )}
        <div
          onClick={() => !d && t.current?.click()}
          onDragOver={(m) => {
            m.preventDefault();
            if (!d) {
              m.currentTarget.classList.add("border-indigo-500", "bg-indigo-950/30");
            }
          }}
          onDragLeave={(m) => {
            m.currentTarget.classList.remove("border-indigo-500", "bg-indigo-950/30");
          }}
          onDrop={(m) => {
            m.preventDefault();
            m.currentTarget.classList.remove("border-indigo-500", "bg-indigo-950/30");
            if (m.dataTransfer.files[0]) {
              k(m.dataTransfer.files[0]);
            }
          }}
          className={`bg-gray-900 border-2 border-dashed rounded-2xl p-10 text-center transition-all shadow-sm mb-4 ${d ? (S ? "border-red-600 bg-red-950/20" : "border-green-600 bg-green-950/20") : "border-gray-700 cursor-pointer hover:border-indigo-500 hover:bg-indigo-950/20"}`}
        >
          {d ? (
            <Fragment>
              {S ? (
                <CircleAlert className="w-12 h-12 text-red-500 mx-auto mb-3" />
              ) : (
                <CircleCheck className="w-12 h-12 text-green-500 mx-auto mb-3" />
              )}
              <p className="text-lg font-medium text-gray-100 mb-1">{d.name}</p>
              <p className="text-sm text-gray-400 mb-4">{(d.size / 1024).toFixed(1)} KB</p>
              {S && (
                <div className="bg-red-950/60 border border-red-700 rounded-md p-3 mb-4 text-sm text-red-200 text-left">
                  <div className="flex items-start gap-2">
                    <CircleAlert className="w-4 h-4 flex-shrink-0 mt-0.5" />
                    <div>
                      <strong className="font-semibold">Couldn't load this CSV</strong>
                      <div className="mt-1 opacity-90">{S}</div>
                    </div>
                  </div>
                </div>
              )}
              <div className="flex gap-2 justify-center">
                <button
                  onClick={(m) => {
                    m.stopPropagation();
                    k(null);
                  }}
                  className="px-4 py-2 bg-gray-950 border border-gray-800 text-gray-200 rounded-md hover:bg-gray-700 text-sm font-medium"
                  disabled={b}
                >
                  Choose different file
                </button>
                {!S && (
                  <button
                    onClick={(m) => {
                      m.stopPropagation();
                      C();
                    }}
                    className="px-6 py-2 bg-indigo-600 text-gray-950 rounded-md hover:bg-indigo-500 text-sm font-medium disabled:opacity-60 disabled:cursor-not-allowed"
                    disabled={b}
                  >
                    {b ? "Loading…" : "Start Testing →"}
                  </button>
                )}
              </div>
            </Fragment>
          ) : (
            <Fragment>
              <Download className="w-12 h-12 text-gray-500 mx-auto mb-3" />
              <p className="text-lg font-medium text-gray-200 mb-1">Drop your CSV file here</p>
              <p className="text-sm text-gray-400">or click to browse</p>
              <input
                ref={t}
                type="file"
                accept=".csv"
                className="hidden"
                onChange={(m) => k(m.target.files[0])}
              />
            </Fragment>
          )}
        </div>
        <div className="text-xs text-gray-500 text-center mb-4">
          Columns: ID, Title and Steps are required. Optional: Module, Feature, Tester [...], Priority, Focus, Log in as,
          Device, Pre-conditions, Test Data, Files to use, Expected Result, Downstream Check, Edge Case, Known issue
        </div>
        <div className="text-center mb-4">
          <button
            onClick={x}
            className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-md text-xs font-medium border transition-all ${p ? "bg-green-950/40 border-green-700 text-green-300" : "bg-gray-900 border-gray-700 text-gray-400 hover:text-indigo-300 hover:border-indigo-700 hover:bg-indigo-950/30"}`}
            title="Copy a prompt for Claude or ChatGPT that writes a test plan spreadsheet (.xlsx) this app can import"
          >
            {p ? (
              <Fragment>
                <CircleCheck className="w-3.5 h-3.5" />
                Prompt copied, paste into Claude/ChatGPT
              </Fragment>
            ) : (
              <Fragment>
                <FileText className="w-3.5 h-3.5" />
                Don't have a sheet? Copy an AI prompt to write one
              </Fragment>
            )}
          </button>
        </div>
        {a && (
          <button
            onClick={r}
            className="w-full mb-4 flex items-center justify-center gap-2 px-4 py-3 bg-gray-900 border-2 border-indigo-700 text-indigo-300 rounded-lg hover:bg-indigo-950/40 hover:border-indigo-500 transition-all font-semibold shadow-sm"
          >
            <ChevronLeft className="w-5 h-5" />
            Back to current session
          </button>
        )}
        <div className="bg-gray-900 rounded-xl p-6 border border-gray-800 shadow-sm mb-4">
          <div className="flex items-center gap-2 mb-3">
            <Users className="w-5 h-5 text-indigo-400" />
            <h2 className="font-semibold text-gray-100">
              Tester Names <span className="text-sm font-normal text-gray-400">(optional)</span>
            </h2>
          </div>
          <p className="text-sm text-gray-400 mb-3">
            Add one or more tester names. You'll be able to pick from this list on each test case page.
          </p>
          <div className="flex gap-2 mb-3">
            <input
              type="text"
              value={s}
              onChange={(m) => l(m.target.value)}
              onKeyDown={(m) => {
                if (m.key === "Enter") {
                  m.preventDefault();
                  g();
                }
              }}
              placeholder="Enter name(s), comma-separated (e.g. Alice, Bob, Carol)"
              className="flex-1 px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
            />
            <button
              onClick={g}
              disabled={!s.trim()}
              className="flex items-center gap-1 px-4 py-2 bg-indigo-600 text-gray-950 rounded-md hover:bg-indigo-500 disabled:opacity-40 disabled:cursor-not-allowed font-medium text-sm"
            >
              <Plus className="w-4 h-4" /> Add
            </button>
          </div>
          {i.length > 0 && (
            <div className="flex flex-wrap gap-2">
              {i.map((m) => (
                <span
                  className="inline-flex items-center gap-1.5 bg-indigo-950/60 text-indigo-300 px-3 py-1 rounded-full text-sm font-medium border border-indigo-800"
                  key={m}
                >
                  {m}
                  <button onClick={() => v(m)} className="hover:bg-indigo-800 rounded-full p-0.5">
                    <X className="w-3 h-3" />
                  </button>
                </span>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
function FocusModeModal({ open: e, onClose: t, testCases: a, currentFocusedIds: r, onApply: o, sheetUrl = "" }) {
  let [s, l] = useState(() => new Set());
  let [i, u] = useState("");
  let [d, c] = useState("flat");
  let [p, h] = useState("");
  let [b, _] = useState("");
  let S =
    EDITION === "Pro"
      ? {
          solid: "bg-emerald-600 text-gray-950 hover:bg-emerald-500",
          tab: "bg-emerald-600 text-gray-950",
          check: "bg-emerald-600 border-emerald-600",
          checkPartial: "bg-emerald-600/40 border-emerald-500",
          link: "text-emerald-300 hover:text-emerald-200",
          inputFocus: "focus:border-emerald-500",
        }
      : {
          solid: "bg-indigo-600 text-gray-950 hover:bg-indigo-500",
          tab: "bg-indigo-600 text-gray-950",
          check: "bg-indigo-600 border-indigo-600",
          checkPartial: "bg-indigo-600/40 border-indigo-500",
          link: "text-indigo-300 hover:text-indigo-200",
          inputFocus: "focus:border-indigo-500",
        };
  useEffect(() => {
    if (e) {
      l(r ? new Set(r) : new Set(a.map((D) => D.__id)));
      u("");
      h("");
      _("");
    }
  }, [e, r, a]);
  if (!e) {
    return null;
  }
  let I = i.trim().toLowerCase();
  let x = I
    ? a.filter(
        (D) =>
          (D.ID || "").toLowerCase().includes(I) ||
          (D.Title || "").toLowerCase().includes(I) ||
          (D.Module || "").toLowerCase().includes(I) ||
          (D.Feature || "").toLowerCase().includes(I),
      )
    : a;
  let g = {};
  let v = [];
  x.forEach((D) => {
    let O = (D.Module || "").trim() || "Other";
    if (!g[O]) {
      g[O] = [];
      v.push(O);
    }
    g[O].push(D);
  });
  let k = v.filter((D) => D !== "Other").concat(v.includes("Other") ? ["Other"] : []);
  let C = (D) => {
    l((O) => {
      let B = new Set(O);
      if (B.has(D)) {
        B.delete(D);
      } else {
        B.add(D);
      }
      return B;
    });
  };
  let m = (D) => {
    let O = D.every((B) => s.has(B.__id));
    l((B) => {
      let ne = new Set(B);
      D.forEach((he) => {
        if (O) {
          ne.delete(he.__id);
        } else {
          ne.add(he.__id);
        }
      });
      return ne;
    });
  };
  let f = () => l(new Set(a.map((D) => D.__id)));
  let w = () => l(new Set());
  let T = () => {
    o(null);
    t();
  };
  let A = () => {
    if (s.size !== 0) {
      if (s.size === a.length) {
        o(null);
      } else {
        o(s);
      }
      t();
    }
  };
  let j = a.length ? Math.min(...a.map((D) => D.__rowNum || 0).filter((D) => D > 0)) : 0;
  let M = a.length ? Math.max(...a.map((D) => D.__rowNum || 0)) : 0;
  let W = parseInt(p, 10);
  let V = parseInt(b, 10);
  let F = !isNaN(W) && !isNaN(V);
  let se = () => {
    if (!F) {
      return;
    }
    let D = Math.min(W, V);
    let O = Math.max(W, V);
    let B = a.filter((ne) => ne.__rowNum >= D && ne.__rowNum <= O).map((ne) => ne.__id);
    l(new Set(B));
  };
  let E = (D) => {
    if (D.key === "Enter") {
      D.preventDefault();
      se();
    }
  };
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 modal-overlay" onClick={t}>
      <div
        className="bg-gray-900 border border-gray-700 rounded-sm w-full max-w-2xl max-h-[calc(100vh-32px)] flex flex-col shadow-2xl"
        onClick={(D) => D.stopPropagation()}
      >
        <div className="flex items-center justify-between px-5 py-3 border-b border-gray-800 flex-shrink-0">
          <div>
            <h2 className="text-base font-bold text-gray-100">Focus tests</h2>
            <div className="text-xs text-gray-400 mt-0.5">
              {s.size} of {a.length} selected
            </div>
          </div>
          <div className="flex items-center gap-3">
            {sheetUrl && (
              <a
                href={sheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-emerald-300 border border-emerald-800 bg-emerald-950/40 rounded-sm hover:bg-emerald-900/50 hover:text-emerald-200 transition-colors"
                title="Open the test sheet in a new tab (row numbers match)"
              >
                <ExternalLink className="w-3.5 h-3.5" />
                Open Google Sheet
              </a>
            )}
            <button onClick={t} className="text-gray-400 hover:text-gray-100 p-1" title="Close">
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>
        <div className="px-5 py-3 border-b border-gray-800 flex items-center gap-2 flex-wrap flex-shrink-0">
          <div className="relative flex-1 min-w-[200px]">
            <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-gray-500" />
            <input
              type="text"
              placeholder="Search ID, title, module, feature..."
              value={i}
              onChange={(D) => u(D.target.value)}
              className={`w-full pl-9 pr-3 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-sm focus:outline-none ${S.inputFocus}`}
            />
          </div>
          <div className="inline-flex border border-gray-700 rounded-sm overflow-hidden">
            <button
              onClick={() => c("flat")}
              className={`px-2.5 py-1.5 text-xs transition-colors ${d === "flat" ? S.tab : "bg-gray-800 text-gray-400 hover:text-gray-200 hover:bg-gray-700"}`}
              title="Flat list in CSV order"
            >
              Flat
            </button>
            <button
              onClick={() => c("grouped")}
              className={`px-2.5 py-1.5 text-xs transition-colors border-l border-gray-700 ${d === "grouped" ? S.tab : "bg-gray-800 text-gray-400 hover:text-gray-200 hover:bg-gray-700"}`}
              title="Group tests by Module"
            >
              Grouped
            </button>
          </div>
          <button onClick={f} className={`text-xs px-2 py-1.5 ${S.link}`}>
            Select all
          </button>
          <button onClick={w} className="text-xs text-gray-400 hover:text-gray-200 px-2 py-1.5">
            Select none
          </button>
        </div>
        <div className="px-5 py-2.5 border-b border-gray-800 flex items-center gap-2 flex-wrap flex-shrink-0 bg-gray-950/40">
          <span className="text-xs text-gray-400 font-medium">Row</span>
          <input
            type="text"
            inputMode="numeric"
            value={p}
            onChange={(D) => h(D.target.value.replace(/\D/g, ""))}
            onKeyDown={E}
            placeholder={String(j)}
            className={`w-14 px-2 py-1 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-600 rounded-sm text-xs text-center focus:outline-none ${S.inputFocus}`}
          />
          <span className="text-xs text-gray-500">to</span>
          <input
            type="text"
            inputMode="numeric"
            value={b}
            onChange={(D) => _(D.target.value.replace(/\D/g, ""))}
            onKeyDown={E}
            placeholder={String(M)}
            className={`w-14 px-2 py-1 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-600 rounded-sm text-xs text-center focus:outline-none ${S.inputFocus}`}
          />
          <button
            onClick={se}
            disabled={!F}
            className={`text-xs px-2.5 py-1 rounded-sm ${S.solid} disabled:bg-gray-800 disabled:text-gray-500 disabled:cursor-not-allowed transition-colors font-medium`}
          >
            Select range
          </button>
          <span className="text-[10px] text-gray-500 ml-auto">
            Rows {j}–{M} available
          </span>
        </div>
        {d === "flat" && (
          <div className="px-3 py-1.5 border-b border-gray-800 flex items-stretch gap-2 text-[10px] text-gray-500 font-semibold flex-shrink-0 bg-gray-900">
            <div className="w-3.5 flex-shrink-0" aria-hidden="true" />
            <div className="w-14 flex-shrink-0 text-right whitespace-nowrap self-center">Cell Row</div>
            <div className="w-px bg-gray-700" aria-hidden="true" />
            <div className="flex-1 self-center">Test Cases</div>
          </div>
        )}
        <div className="flex-1 overflow-y-auto px-3 py-3">
          {k.length === 0 && (
            <div className="text-center text-gray-500 py-8 text-sm">No tests match your search.</div>
          )}
          {d === "flat" &&
            x.map((D) => {
              let O = s.has(D.__id);
              return (
                <button
                  onClick={() => C(D.__id)}
                  className="w-full flex items-start gap-2 px-3 py-1.5 hover:bg-gray-800/60 transition-colors text-left rounded-sm"
                  key={D.__id}
                >
                  <div
                    className={`w-4 h-4 rounded-[4px] border-2 flex items-center justify-center flex-shrink-0 mt-0.5 ${O ? S.check : "border-gray-600"}`}
                  >
                    {O && <Check className="w-3 h-3 text-gray-950" strokeWidth={3} />}
                  </div>
                  <div
                    className="w-14 flex-shrink-0 text-right text-[11px] font-mono text-gray-500 pt-px tabular-nums select-none"
                    title={`CSV row ${D.__rowNum}`}
                  >
                    Row {D.__rowNum}
                  </div>
                  <div className="flex-1 min-w-0">
                    <div className="text-[11px] text-gray-500">
                      <span className="font-mono text-gray-400">{D.ID}</span>
                      <span> · {D.Module || "—"}</span>
                      {D.Feature && String(D.Feature).trim() !== "—" && <span> · {D.Feature}</span>}
                    </div>
                    <div className="text-sm text-gray-200 truncate">{D.Title || "Untitled"}</div>
                  </div>
                </button>
              );
            })}
          {d === "grouped" &&
            k.map((D) => {
              let O = g[D];
              let B = O.filter((ie) => s.has(ie.__id)).length;
              let ne = B === O.length;
              let he = B > 0 && !ne;
              return (
                <div className="mb-4 last:mb-0" key={D}>
                  <button
                    onClick={() => m(O)}
                    className="w-full flex items-center gap-2 px-3 py-2 bg-gray-800 hover:bg-gray-750 border border-gray-700 rounded-sm transition-colors"
                  >
                    <div
                      className={`w-4 h-4 rounded-[4px] border-2 flex items-center justify-center flex-shrink-0 ${ne ? S.check : he ? S.checkPartial : "border-gray-600"}`}
                    >
                      {ne && <Check className="w-3 h-3 text-gray-950" strokeWidth={3} />}
                      {he && <div className="w-2 h-0.5 bg-white" />}
                    </div>
                    <span className="font-semibold text-sm text-gray-100">{D}</span>
                    <span className="text-xs text-gray-400 ml-auto">
                      {B} / {O.length}
                    </span>
                  </button>
                  <div className="ml-2 mt-1">
                    {O.map((ie) => {
                      let ue = s.has(ie.__id);
                      return (
                        <button
                          onClick={() => C(ie.__id)}
                          className="w-full flex items-start gap-2 px-3 py-1.5 hover:bg-gray-800/60 transition-colors text-left rounded-sm"
                          key={ie.__id}
                        >
                          <div
                            className={`w-4 h-4 rounded-[4px] border-2 flex items-center justify-center flex-shrink-0 mt-0.5 ${ue ? S.check : "border-gray-600"}`}
                          >
                            {ue && <Check className="w-3 h-3 text-gray-950" strokeWidth={3} />}
                          </div>
                          <div
                            className="w-14 flex-shrink-0 text-right text-[11px] font-mono text-gray-500 pt-px tabular-nums select-none"
                            title={`CSV row ${ie.__rowNum}`}
                          >
                            Row {ie.__rowNum}
                          </div>
                          <div className="flex-1 min-w-0">
                            <div className="text-[11px] text-gray-500">
                              <span className="font-mono text-gray-400">{ie.ID}</span>
                              <span> · {ie.Module || "—"}</span>
                              {ie.Feature && String(ie.Feature).trim() !== "—" && (
                                <span> · {ie.Feature}</span>
                              )}
                            </div>
                            <div className="text-sm text-gray-200 truncate">{ie.Title || "Untitled"}</div>
                          </div>
                        </button>
                      );
                    })}
                  </div>
                </div>
              );
            })}
        </div>
        <div className="px-5 py-3 border-t border-gray-800 flex items-center justify-between gap-2 flex-shrink-0">
          {r ? (
            <button onClick={T} className="text-xs text-gray-400 hover:text-gray-200">
              Clear focus filter
            </button>
          ) : (
            <span />
          )}
          <div className="flex gap-2">
            <button
              onClick={t}
              className="px-3 py-1.5 text-sm text-gray-300 hover:text-gray-100 hover:bg-gray-800 rounded-sm transition-colors"
            >
              Cancel
            </button>
            <button
              onClick={A}
              disabled={s.size === 0}
              className={`px-4 py-1.5 text-sm rounded-sm font-medium transition-colors ${S.solid} disabled:bg-gray-700 disabled:text-gray-500 disabled:cursor-not-allowed`}
            >
              {s.size === a.length ? "Show all" : `Apply (${s.size})`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
function InfoField({ label: e, value: t, highlight: a }) {
  return (
    <div>
      <div className="text-xs font-medium text-gray-400 mb-1">{e}</div>
      <div
        className={`text-sm whitespace-pre-wrap ${a ? "bg-amber-950/30 border-l-4 border-amber-500 px-3 py-2 rounded text-amber-100" : "text-gray-200"}`}
      >
        {normalizePath(t)}
      </div>
    </div>
  );
}
// ---- Test Overview: a read-only, sheet-like page of every test and result, for anyone in the company with the link ----
// Opened with ?session=<id>&view=overview&key=<report key> (same key as the findings report; older "public" / "manager" links still work).
// Rows = tests, grouped by module; columns = each tester's result, notes and evidence, then developers.
var managerUrl = (sessionId, key) => `${window.location.origin}${window.location.pathname}?session=${sessionId}&view=overview&key=${key}`;
var STATUS_RANK = { Fail: 5, Blocked: 4, "Needs Review": 3, Pass: 2, "Not Tested": 1 };
function ManagerNotes({ text }) {
  let [open, setOpen] = useState(false);
  if (!text || !String(text).trim()) return <span className="text-gray-600">—</span>;
  let long = String(text).length > 140 || String(text).split("\n").length > 3;
  return (
    <div>
      <div className={`whitespace-pre-wrap text-gray-200 ${open ? "" : "line-clamp-3"}`}>{normalizePath(text)}</div>
      {long && (
        <button onClick={() => setOpen(!open)} className="mt-0.5 text-[11px] text-gray-400 hover:text-gray-100">
          {open ? "Show less" : "Show more"}
        </button>
      )}
    </div>
  );
}
// Steps column: numbered list, first 4 shown, "Show all" for the rest.
function ManagerSteps({ steps }) {
  let [open, setOpen] = useState(false);
  let list = (Array.isArray(steps) ? steps : []).filter((x) => String(x || "").trim());
  if (!list.length) return <span className="text-gray-600">—</span>;
  let shown = open ? list : list.slice(0, 4);
  return (
    <div>
      <ol className="space-y-0.5">
        {shown.map((x, i) => (
          <li key={i} className="flex gap-1.5">
            <span className="font-mono text-[11px] text-gray-500 w-4 text-right flex-shrink-0 leading-5">{i + 1}.</span>
            <span className="text-gray-200">{normalizePath(x)}</span>
          </li>
        ))}
      </ol>
      {list.length > 4 && (
        <button onClick={() => setOpen(!open)} className="mt-0.5 ml-[22px] text-[11px] text-gray-400 hover:text-gray-100">
          {open ? "Show fewer" : `Show all ${list.length} steps`}
        </button>
      )}
    </div>
  );
}
// Under a tester's notes: the steps they flagged (needs review / unable to proceed) or left a note on.
function ManagerStepFlags({ f, steps, replies = [] }) {
  let checks = f?.step_checks || {};
  let notes = f?.step_notes || {};
  let rows = (Array.isArray(steps) ? steps : [])
    .map((x, i) => ({
      i,
      mark: checks[i],
      note: (notes[i] || "").trim(),
      replies: replies.filter((r) => r.step_key === String(i) && (r.note || "").trim()),
    }))
    .filter((r) => r.mark === "review" || r.mark === "blocked" || r.note || r.replies.length);
  if (!rows.length) return null;
  return (
    <div className="mt-1.5 space-y-1">
      {rows.map((r) => (
        <div key={r.i} className="text-xs">
          <span className="text-gray-400">Step {r.i + 1}</span>
          {r.mark === "blocked" && <span className="ml-1.5 font-semibold text-red-300">Unable to proceed</span>}
          {r.mark === "review" && <span className="ml-1.5 font-semibold text-yellow-300">Needs review</span>}
          {r.note && <div className="text-gray-300 whitespace-pre-wrap">{normalizePath(r.note)}</div>}
          {r.replies.map((rp) => (
            <div key={rp.developer_name} className="mt-0.5 pl-2 border-l-2 border-gray-600 rounded-none">
              <span className="text-gray-400">Reply from {rp.developer_name}:</span>{" "}
              <span className="text-gray-300 whitespace-pre-wrap">{normalizePath(rp.note)}</span>
            </div>
          ))}
        </div>
      ))}
    </div>
  );
}
function ManagerDevChip({ m }) {
  let fx = m.status === "fixed";
  let nm = isNotMerged(m);
  let label = m.status === "in_progress" ? "In progress" : fx ? (nm ? "Fixed" : "Ready to retest") : "Note";
  let cls =
    m.status === "in_progress" ? "bg-wip-600/20 text-wip-300" : fx ? (nm ? "border border-sky-500/60 text-sky-300" : "bg-sky-500/25 text-sky-200") : "bg-gray-800 text-gray-300";
  return (
    <span className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded-sm text-[11px] font-medium whitespace-nowrap ${cls}`} title={m.done_at ? new Date(m.done_at).toLocaleString() : undefined}>
      {m.developer_name}: {label}
    </span>
  );
}
function ManagerView({ sessionId, accessKey }) {
  let [state, setState] = useState({ loading: true, error: "", session: null, tests: [], findings: [], marks: [], at: null });
  let [q, setQ] = useState("");
  let [show, setShow] = useState("all");
  let [viewer, setViewer] = useState(null); // { kind: "shots" | "recs", list, idx }
  let [tab, setTab] = useState(""); // which tester's results the table shows (tabs at the bottom, as in the app)
  // Other findings (not tied to a test): the fixed last tab, read-only here.
  let other = useOtherFindings(sessionId);
  let [otherOpen, setOtherOpen] = useState(false);
  let ovPhone = useIsMobile(640);
  // Plain list in sheet order (default), or grouped by module. Remembered on this device.
  let [ovGrouped, setOvGrouped] = useState(() => {
    try {
      return localStorage.getItem("uat-pro-overview-grouped") === "1";
    } catch {
      return false;
    }
  });
  let pickGrouped = (v) => {
    setOvGrouped(v);
    try {
      localStorage.setItem("uat-pro-overview-grouped", v ? "1" : "0");
    } catch {}
  };
  let load = async () => {
    try {
      // The report key is checked by the database; a right key lets this browser read the session.
      let { data: okKey } = await supabase.rpc("join_report", { sid: sessionId, key: accessKey || "" });
      let { data: s, error: e1 } = okKey === true ? await supabase.from("sessions").select("*").eq("id", sessionId).single() : { data: null, error: null };
      if (e1 || !s) {
        setState((p) => ({ ...p, loading: false, error: "invalid" }));
        return;
      }
      let [t, f, m, d] = await Promise.all([
        supabase.from("test_cases").select("*").eq("session_id", sessionId).order("position", { ascending: true }),
        supabase.from("findings").select("*").eq("session_id", sessionId),
        supabase.from("done_marks").select("*").eq("session_id", sessionId),
        supabase.from("dev_step_notes").select("*").eq("session_id", sessionId),
      ]);
      if (t.error || f.error || m.error) throw t.error || f.error || m.error;
      setState({ loading: false, error: "", session: s, tests: t.data || [], findings: f.data || [], marks: m.data || [], replies: d.error ? [] : d.data || [], at: new Date() });
    } catch (err) {
      setState((p) => ({ ...p, loading: false, error: err.message || "Couldn’t load the results" }));
    }
  };
  useEffect(() => {
    load();
    let iv = setInterval(load, 60000);
    return () => clearInterval(iv);
  }, [sessionId, accessKey]);
  useEffect(() => {
    if (state.session) document.title = `${state.session.name} · Test Overview – UAT Collaborator`;
  }, [state.session]);
  if (state.loading) return <div className="min-h-screen bg-gray-950 flex items-center justify-center text-sm text-gray-400">Loading…</div>;
  if (state.error === "invalid")
    return (
      <div className="min-h-screen bg-gray-950 flex items-center justify-center p-6">
        <div className="max-w-sm text-center">
          <div className="text-base font-semibold text-gray-100 mb-1.5">This link isn’t working</div>
          <div className="text-sm text-gray-400">The admin may have turned the link off or reset it. Ask them for the current link.</div>
        </div>
      </div>
    );
  if (state.error)
    return <div className="min-h-screen bg-gray-950 flex items-center justify-center p-6 text-sm text-red-300">{state.error}</div>;

  let { session, tests, findings, marks } = state;
  let replies = state.replies || [];
  let testers = Array.isArray(session.testers) && session.testers.length ? session.testers : Array.from(new Set(findings.map((f) => f.tester_name)));
  let F = {};
  findings.forEach((f) => ((F[f.test_case_id] ||= {})[f.tester_name] = f));
  let M = {};
  marks.forEach((m) => (M[m.test_case_id] ||= []).push(m));
  let overall = (t) => {
    let best = "Not Tested";
    testers.forEach((n) => {
      let st = F[t.id]?.[n]?.status || "Not Tested";
      if ((STATUS_RANK[st] || 0) > (STATUS_RANK[best] || 0)) best = st;
    });
    return best;
  };
  let counts = {};
  tests.forEach((t) => (counts[overall(t)] = (counts[overall(t)] || 0) + 1));
  let tested = tests.length - (counts["Not Tested"] || 0);
  let readyRetest = tests.filter((t) => (M[t.id] || []).some((m) => m.status === "fixed" && !isNotMerged(m))).length;
  let needle = q.trim().toLowerCase();
  let visible = tests.filter((t) => {
    let o = overall(t);
    if (show === "issues" && !isIssueStatus(o)) return false;
    if (show === "notrun" && o !== "Not Tested") return false;
    if (show === "pass" && o !== "Pass") return false;
    if (!needle) return true;
    let hay = [t.test_id, t.title, t.module, t.feature, ...testers.map((n) => F[t.id]?.[n]?.notes || ""), ...(t.steps || [])].join(" ").toLowerCase();
    return hay.includes(needle);
  });
  let groups = ovGrouped ? groupByModule(visible) : [{ module: "", items: visible }];
  let hasResults = (n) => findings.some((f) => f.tester_name === n && ((f.status && f.status !== "Not Tested") || (f.notes || "").trim()));
  // Default tab: the first tester who has logged something.
  let cur = testers.includes(tab) ? tab : testers.find(hasResults) || testers[0] || "";
  let tabStats = {};
  testers.forEach((n) => {
    let mine = findings.filter((f) => f.tester_name === n);
    let share = assignedTo(tests, n);
    let scopeIds = new Set((share.length ? share : tests).map((x) => x.id));
    tabStats[n] = {
      done: mine.filter((f) => scopeIds.has(f.test_case_id) && f.status && f.status !== "Not Tested").length,
      total: scopeIds.size,
      issues: mine.filter((f) => isIssueStatus(f.status)).length,
    };
  });
  let colCount = 8;
  let th = "px-3 py-2 text-left text-xs font-medium text-gray-400 whitespace-nowrap border-b border-r border-gray-800 bg-gray-900";
  let td = "px-3 py-2 align-top border-b border-r border-gray-800 text-[13px]";
  return (
    <div className="app-vh bg-gray-950 flex flex-col">
      <header className="flex-shrink-0 bg-gray-900 border-b border-gray-800">
        <div className="px-4 sm:px-6 py-3 flex items-center gap-3 flex-wrap">
          <div className="flex-1 min-w-0">
            <div className="text-xs text-gray-500">Test Overview · read-only</div>
            <h1 className="text-lg font-semibold text-gray-100 truncate">{session.name}</h1>
          </div>
          <span className="text-xs text-gray-500" title="Refreshes every minute">
            Updated {state.at ? state.at.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) : ""}
          </span>
          <button onClick={load} className="h-[38px] px-3 inline-flex items-center gap-1.5 border border-gray-700 rounded-sm text-sm text-gray-300 hover:text-gray-100 hover:border-gray-600" title="Refresh now">
            <RefreshCw className="w-4 h-4" /> Refresh
          </button>
          <AdminThemeButton />
        </div>
        <div className="px-4 sm:px-6 pb-3 flex items-center gap-x-5 gap-y-2 flex-wrap text-sm">
          <div className="w-48">
            <StatusSplitBar counts={counts} />
            <div className="text-xs text-gray-400 mt-1">
              {tested} of {tests.length} tested
            </div>
          </div>
          {[
            ["Pass", "bg-green-500"],
            ["Fail", "bg-red-500"],
            ["Blocked", "bg-orange-500"],
            ["Needs Review", "bg-yellow-500"],
            ["Not Tested", "border-[1.5px] border-gray-500"],
          ].map(([k, c]) => (
            <span key={k} className="inline-flex items-center gap-1.5 text-gray-300">
              <span className={`w-2 h-2 rounded-full ${c}`} />
              {getTesterStatus(k).label} <span className="tabular-nums text-gray-100 font-semibold">{counts[k] || 0}</span>
            </span>
          ))}
          <span className="inline-flex items-center gap-1.5 text-sky-300">
            <RefreshCw className="w-3.5 h-3.5" /> Ready to retest <span className="tabular-nums font-semibold">{readyRetest}</span>
          </span>
        </div>
        <div className="px-4 sm:px-6 pb-3 flex items-center gap-2 flex-wrap">
          <div className="flex bg-gray-800 p-0.5 rounded-sm text-xs" role="group" aria-label="Show">
            {[
              ["all", `All ${tests.length}`],
              ["issues", "Needs attention"],
              ["notrun", "Not run"],
              ["pass", "Passed"],
            ].map(([k, l]) => (
              <button key={k} onClick={() => setShow(k)} aria-pressed={show === k} className={`px-3 h-7 rounded-sm ${show === k ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}>
                {l}
              </button>
            ))}
          </div>
          <label className="flex items-center gap-2 h-8 px-2.5 bg-gray-950 border border-gray-800 rounded-sm text-gray-500 w-full sm:w-72">
            <Search className="w-4 h-4" />
            <input value={q} onChange={(ev) => setQ(ev.target.value)} placeholder="Search tests and notes" className="flex-1 min-w-0 bg-transparent text-base sm:text-sm text-gray-100 placeholder-gray-500 focus:outline-none" />
          </label>
          <div className="flex bg-gray-800 p-0.5 rounded-sm text-xs" role="group" aria-label="List order">
            {[
              [true, "Grouped by module"],
              [false, "Sheet order"],
            ].map(([k, l]) => (
              <button key={l} onClick={() => pickGrouped(k)} aria-pressed={ovGrouped === k} className={`px-3 h-7 rounded-sm ${ovGrouped === k ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}>
                {l}
              </button>
            ))}
          </div>
          <span className="text-xs text-gray-500">Showing {visible.length}</span>
        </div>
      </header>
      {otherOpen ? (
        <OtherFindingsView other={other} sessionId={sessionId} me="" role="view" modules={Array.from(new Set(tests.map((x) => x.module).filter(Boolean)))} phone={ovPhone} />
      ) : (
      /* Only the table scrolls, so its header row and the Test column stay in view, like a sheet. */
      <div className="flex-1 min-h-0 overflow-auto">
        <table className="border-separate border-spacing-0 min-w-full">
          <thead className="sticky top-0 z-20">
            <tr>
              <th className={`${th} sticky left-0 z-10 w-[150px] min-w-[150px] sm:w-auto sm:min-w-[300px]`}>Test</th>
              <th className={`${th} min-w-[280px]`}>Steps</th>
              <th className={th}>Priority</th>
              <th className={th} title="The worst result across all testers">Overall</th>
              <th className={th}>{cur ? `${cur}’s result` : "Result"}</th>
              <th className={`${th} min-w-[280px]`}>Notes</th>
              <th className={th}>Evidence</th>
              <th className={th}>Developers</th>
            </tr>
          </thead>
          <tbody>
            {visible.length === 0 && (
              <tr>
                <td colSpan={colCount} className="px-4 py-10 text-center text-sm text-gray-500">
                  No tests match.
                </td>
              </tr>
            )}
            {groups.map((g) => (
              <Fragment key={g.module}>
                {groups.length > 1 && (
                  <tr>
                    <td colSpan={colCount} className="px-3 py-1.5 bg-gray-800/70 border-b border-gray-800 text-xs font-semibold text-gray-200">
                      <span className="sticky left-3">
                        {g.module} <span className="font-normal text-gray-400">· {g.items.length}</span>
                      </span>
                    </td>
                  </tr>
                )}
                {g.items.map((t) => {
                  let o = overall(t);
                  return (
                    <tr key={t.id} className="hover:bg-gray-900/60">
                      <td className={`${td} sticky left-0 z-10 bg-gray-950 w-[150px] min-w-[150px] max-w-[150px] sm:w-auto sm:min-w-[300px] sm:max-w-[380px]`}>
                        {/* On phones the ID sits above the title, so the pinned column can stay narrow. */}
                        <div className="flex flex-col sm:flex-row items-start gap-0.5 sm:gap-2">
                          <span className="font-mono text-[11px] text-gray-500 sm:mt-0.5 flex-shrink-0">{t.test_id || "—"}</span>
                          <div className="min-w-0">
                            <a
                              href={testLinkUrl(sessionId, linkIdOf(t))}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="text-gray-100 font-medium hover:underline underline-offset-2"
                              title="Open this test in the app (you’ll be asked to sign in)"
                            >
                              {t.title || "Untitled"}
                            </a>
                            {/* In sheet order there are no module bands, so the module shows here instead. */}
                            {(!ovGrouped && t.module) || (t.feature && t.feature !== "—") || t.focus ? (
                              <div className="text-[11px] text-gray-500 mt-0.5">
                                {[!ovGrouped && t.module, t.feature !== "—" && t.feature, t.focus].filter(Boolean).join(" · ")}
                              </div>
                            ) : null}
                          </div>
                        </div>
                      </td>
                      <td className={`${td} min-w-[280px] max-w-[380px]`}>
                        <ManagerSteps steps={t.steps} />
                      </td>
                      <td className={`${td} font-mono text-xs text-gray-400`}>{t.priority || "—"}</td>
                      <td className={td}>
                        <StatusPill status={o} />
                      </td>
                      {[cur].filter(Boolean).map((n) => {
                        let f = F[t.id]?.[n];
                        let st = f?.status || "Not Tested";
                        let shots = (f?.screenshots || []).filter((z) => z && z.url);
                        let recs = (f?.recordings || []).filter((z) => z && z.url);
                        let sev = getSeverity(f?.bug_severity);
                        return (
                          <Fragment key={n}>
                            <td className={td}>
                              <div className="flex flex-col items-start gap-1">
                                <StatusPill status={st} />
                                {sev && isFailureStatus(st) && <span className="text-[11px] text-gray-400">{sev.value}</span>}
                              </div>
                            </td>
                            <td className={`${td} min-w-[280px] max-w-[460px]`}>
                              <FigureContext.Provider value={{ shots, open: (i) => setViewer({ kind: "shots", list: shots, idx: i }) }}>
                                <ManagerNotes text={f?.notes} />
                                <ManagerStepFlags
                                  f={f}
                                  steps={t.steps}
                                  replies={replies.filter((r) => r.test_case_id === t.id && (!r.tester_name || r.tester_name === n))}
                                />
                              </FigureContext.Provider>
                            </td>
                            <td className={td}>
                              {shots.length || recs.length ? (
                                <div className="flex flex-wrap gap-1 max-w-[180px]">
                                  {shots.map((z, i) => (
                                    <button
                                      key={z.path || i}
                                      onClick={() => setViewer({ kind: "shots", list: shots, idx: i })}
                                      className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-sm border border-gray-700 text-[11px] text-gray-200 hover:border-gray-500 whitespace-nowrap"
                                      title={(z.annotations || []).length ? "Screenshot with annotations" : "Screenshot"}
                                    >
                                      <ImageIcon className="w-3 h-3" /> Fig. {i + 1}
                                    </button>
                                  ))}
                                  {recs.map((z, i) => (
                                    <button
                                      key={i}
                                      onClick={() => setViewer({ kind: "recs", list: recs, idx: i })}
                                      className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-sm border border-gray-700 text-[11px] text-gray-200 hover:border-gray-500 whitespace-nowrap"
                                      title="Play recording"
                                    >
                                      <Play className="w-3 h-3" /> Rec {i + 1}
                                    </button>
                                  ))}
                                </div>
                              ) : (
                                <span className="text-gray-600">—</span>
                              )}
                            </td>
                          </Fragment>
                        );
                      })}
                      <td className={`${td} min-w-[220px] max-w-[360px]`}>
                        {(M[t.id] || []).filter((m) => m.status || (m.note || "").trim()).length ? (
                          <div className="flex flex-col gap-1.5">
                            {(M[t.id] || [])
                              .filter((m) => m.status || (m.note || "").trim())
                              .map((m) => (
                                <div key={m.developer_name}>
                                  <ManagerDevChip m={m} />
                                  {(m.note || "").trim() && <div className="mt-0.5 text-xs text-gray-400 whitespace-pre-wrap">{normalizePath(m.note)}</div>}
                                </div>
                              ))}
                          </div>
                        ) : (
                          <span className="text-gray-600">—</span>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </Fragment>
            ))}
          </tbody>
        </table>
      </div>
      )}
      {testers.length > 0 && (
        <TesterTabBar
          names={testers}
          active={cur}
          onSelect={(n) => {
            setOtherOpen(false);
            setTab(n);
          }}
          stats={tabStats}
          extra={{ active: otherOpen, count: other.rows.length, onClick: () => setOtherOpen(true) }}
        />
      )}
      {viewer && viewer.kind === "shots" && <ScreenshotLightbox screenshots={viewer.list} startIdx={viewer.idx} onClose={() => setViewer(null)} />}
      {viewer && viewer.kind === "recs" && <RecordingPlayer recordings={viewer.list} startIdx={viewer.idx} onClose={() => setViewer(null)} />}
    </div>
  );
}
function App() {
  if (EDITION !== "Pro") {
    return <LightApp />;
  }
  let [e, t] = useState(() => readRoute());
  let [auth, setAuth] = useState("pending"); // "pending" | "ready" | error message
  useEffect(() => {
    let r = () => t(readRoute());
    window.addEventListener("popstate", r);
    return () => window.removeEventListener("popstate", r);
  }, []);
  useEffect(() => {
    ensureSignedIn().then(
      () => setAuth("ready"),
      (err) => setAuth(/anonymous/i.test(err?.message || "") ? "Sign-in is turned off for this app. Ask your admin to turn on anonymous sign-ins in Supabase." : err?.message || "Couldn’t connect. Check your internet and reload."),
    );
  }, []);
  let a;
  if (auth === "pending") {
    a = <Notice>Loading…</Notice>;
  } else if (auth !== "ready") {
    a = <Notice variant="error">{auth}</Notice>;
  } else if (e.role === "manager") {
    a = <ManagerView sessionId={e.sessionId} accessKey={e.key} />;
  } else if (e.role === "tester") {
    a = <TesterEntry sessionId={e.sessionId} />;
  } else if (e.role === "dev") {
    a = <DevEntry sessionId={e.sessionId} />;
  } else if (e.role === "picker") {
    a = <PortalPicker sessionId={e.sessionId} />;
  } else {
    a = (
      <AdminGate>
        <AdminPortal />
      </AdminGate>
    );
  }
  return (
    <Fragment>
      {a}
      <GlobalTooltip />
    </Fragment>
  );
}
function GlobalTooltip() {
  let [e, t] = useState(null);
  let a = useRef(null);
  let r = useRef({
    el: null,
    saved: null,
  });
  useEffect(() => {
    if (typeof window === "undefined" || !window.matchMedia("(hover: hover)").matches) {
      return;
    }
    let o = () => {
      let { el: u, saved: d } = r.current;
      if (u && d !== null) {
        // Put the text back, unless the app gave the element a new one meanwhile (e.g. a toggle was clicked).
        try {
          if (!u.getAttribute("title")) u.setAttribute("title", d);
        } catch {}
        try {
          u.removeAttribute("data-tt-saved");
        } catch {}
      }
      r.current = {
        el: null,
        saved: null,
      };
    };
    let s = (u) => {
      let d = u.target;
      // elements can also carry their tooltip in data-tip, which the browser never shows itself.
      let tipText = (el) => (el && el.getAttribute ? el.getAttribute("title") || el.getAttribute("data-tip") || "" : "");
      while (d && d !== document.body && !tipText(d)) {
        d = d.parentElement;
      }
      if (!d || d === document.body || d === r.current.el) {
        return;
      }
      let c = d.tagName;
      if (c === "INPUT" || c === "TEXTAREA" || c === "SELECT") {
        return;
      }
      o();
      let hasTitle = !!d.getAttribute("title");
      let p = tipText(d);
      r.current = {
        el: d,
        saved: hasTitle ? p : null,
      };
      if (hasTitle) {
        d.setAttribute("data-tt-saved", p);
        d.removeAttribute("title");
      }
      let h = d.getBoundingClientRect();
      t({
        text: p,
        anchorTop: h.top,
        anchorBottom: h.bottom,
        anchorCx: h.left + h.width / 2,
      });
    };
    let l = (u) => {
      let { el: d } = r.current;
      if (!d) {
        return;
      }
      let c = u.relatedTarget;
      if (!c || !d.contains || !d.contains(c)) {
        o();
        t(null);
      }
    };
    let i = () => {
      o();
      t(null);
    };
    // A click can change the hovered element's tooltip (toggles say what they'll do next): show the new text.
    let refresh = () => {
      let el = r.current.el;
      if (!el) return;
      setTimeout(() => {
        if (r.current.el !== el) return;
        let fresh = el.getAttribute("title");
        if (fresh) {
          el.setAttribute("data-tt-saved", fresh);
          el.removeAttribute("title");
          r.current.saved = fresh;
        } else if (r.current.saved === null) {
          fresh = el.getAttribute("data-tip");
        }
        if (fresh) t((prev) => (prev ? { ...prev, text: fresh } : prev));
      }, 0);
    };
    document.addEventListener("click", refresh);
    document.addEventListener("mouseover", s);
    document.addEventListener("mouseout", l);
    window.addEventListener("scroll", i, true);
    window.addEventListener("blur", i);
    window.addEventListener("resize", i);
    document.addEventListener("keydown", (u) => {
      if (u.key === "Escape") {
        i();
      }
    });
    return () => {
      document.removeEventListener("click", refresh);
      document.removeEventListener("mouseover", s);
      document.removeEventListener("mouseout", l);
      window.removeEventListener("scroll", i, true);
      window.removeEventListener("blur", i);
      window.removeEventListener("resize", i);
      o();
    };
  }, []);
  useLayoutEffect(() => {
    if (!e || !a.current) {
      return;
    }
    let o = a.current;
    let s = o.offsetWidth;
    let l = o.offsetHeight;
    let i = window.innerWidth;
    let u = window.innerHeight;
    let d = 6;
    let c = e.anchorBottom + d;
    if (c + l > u - 4) {
      c = Math.max(4, e.anchorTop - l - d);
    }
    let p = e.anchorCx - s / 2;
    p = Math.max(4, Math.min(p, i - s - 4));
    o.style.top = `${c}px`;
    o.style.left = `${p}px`;
    o.style.opacity = "1";
  }, [e]);
  if (e) {
    return (
      <div
        ref={a}
        role="tooltip"
        style={{
          position: "fixed",
          top: 0,
          left: 0,
          opacity: 0,
          zIndex: 9999,
          pointerEvents: "none",
        }}
        className="bg-gray-950 border border-gray-700 text-gray-100 text-xs px-2 py-1 rounded-sm shadow-lg max-w-xs whitespace-pre-line"
      >
        {e.text}
      </div>
    );
  } else {
    return null;
  }
}
function readRoute() {
  let e = new URLSearchParams(window.location.search);
  let t = e.get("role");
  let a = e.get("session") || null;
  if (a && ["overview", "public", "manager"].includes(e.get("view"))) {
    return { role: "manager", sessionId: a, key: e.get("key") || "" };
  }
  if (a && (t === "tester" || t === "dev")) {
    return {
      role: t,
      sessionId: a,
    };
  } else if (a) {
    return {
      role: "picker",
      sessionId: a,
    };
  } else {
    return {
      role: "admin",
      sessionId: null,
    };
  }
}
var randomCode = () => String(Math.floor(1000 + Math.random() * 9000));
var portalUrl = (e, t) => `${window.location.origin + window.location.pathname}?role=${e}&session=${t}`;
// ---- Links to one test ----
// "?session=…&test=SA-01&tab=Dane" opens the role picker, then that test (on that tester's tab).
var testLinkUrl = (sid, testId, tab) =>
  `${window.location.origin + window.location.pathname}?session=${sid}&test=${encodeURIComponent(testId)}${tab ? `&tab=${encodeURIComponent(tab)}` : ""}`;
var deepLinkParams = () => {
  let e = new URLSearchParams(window.location.search);
  return { test: e.get("test") || "", tab: e.get("tab") || "" };
};
// Keeps ?test / ?tab when the picker switches to a portal URL.
var withDeepLink = (url) => {
  let { test, tab } = deepLinkParams();
  return url + (test ? `&test=${encodeURIComponent(test)}` : "") + (tab ? `&tab=${encodeURIComponent(tab)}` : "");
};
// Opens the linked test once the portal has loaded its tests. After that, keeps the address bar
// on the open test (and tester tab), so the browser's own URL can be copied and shared, and a
// reload comes back to the same test. Returns a ref holding a linked test still waiting for its
// tab to switch: tab-change effects open it instead of the tab's first test.
function useOpenLinkedTest(testCases, tabNames, selectTest, setTab, { sessionId, role, selectedId, tab }) {
  let done = useRef(false);
  let pending = useRef(null);
  useEffect(() => {
    try {
      localStorage.setItem(LAST_ROLE_KEY(sessionId), role);
    } catch {}
  }, [sessionId, role]);
  useEffect(() => {
    if (done.current || !testCases?.length) return;
    let { test, tab: linkTab } = deepLinkParams();
    done.current = true;
    if (!test && !linkTab) return;
    let hit = null;
    if (test) {
      let t = test.toLowerCase();
      hit = testCases.find((r) => String(r.test_id || "").toLowerCase() === t) || testCases.find((r) => r.id === test);
    }
    if (linkTab && tabNames?.includes(linkTab) && linkTab !== tab) {
      pending.current = hit?.id || null;
      setTab(linkTab);
    }
    if (hit) selectTest(hit.id);
  }, [testCases, tabNames]);
  useEffect(() => {
    if (!done.current) return;
    let tc = (testCases || []).find((r) => r.id === selectedId);
    let next = window.location.pathname + testAddress({ sessionId, testId: linkIdOf(tc), tab });
    if (next !== window.location.pathname + window.location.search) window.history.replaceState(null, "", next);
  }, [selectedId, tab, testCases]);
  return pending;
}
// Set by the portals so each test header can offer "Copy link".
var TestLinkContext = createContext(null);
var sessionUrl = (e) => `${window.location.origin + window.location.pathname}?session=${e}`;
var navigateTo = (e) => {
  window.location.assign(e);
};
// ---------------------------------------------------------------------------
// Admin lock: a 4-digit code stored in Supabase (table app_settings, key "admin_code").
// The code can't be read through the app; it's only checked by the check_admin_code()
// database function. Change it in Supabase > Table Editor > app_settings.
// ---------------------------------------------------------------------------
var ADMIN_CODE_KEY = "uat-pro-admin-code";
var AdminLockContext = createContext(null);
var checkAdminCode = async (e) => {
  let { data: t, error: a } = await supabase.rpc("check_admin_code", { code: e });
  if (a) {
    let r = new Error(a.message || "Check failed");
    r.setup = /check_admin_code|PGRST202|does not exist|schema cache/i.test(`${a.code || ""} ${a.message || ""}`);
    throw r;
  }
  return t === true;
};
function AdminGate({ children: e }) {
  let [t, a] = useState("checking");
  let [r, o] = useState("");
  let [s, l] = useState("");
  let [i, u] = useState(false);
  let d = useRef(null);
  let c = () => {
    try {
      localStorage.removeItem(ADMIN_CODE_KEY);
    } catch {}
    supabase.rpc("admin_sign_out").then(() => {}, () => {});
    o("");
    l("");
    a("locked");
  };
  useEffect(() => {
    let h = false;
    (async () => {
      let b = null;
      try {
        b = localStorage.getItem(ADMIN_CODE_KEY);
      } catch {}
      if (!b) {
        a("locked");
        return;
      }
      try {
        let _ = await checkAdminCode(b);
        if (!h) a(_ ? "open" : "locked");
        if (!_) c();
      } catch (_) {
        if (!h) a(_.setup ? "setup" : "locked");
      }
    })();
    return () => {
      h = true;
    };
  }, []);
  useEffect(() => {
    if (t === "locked") setTimeout(() => d.current?.focus(), 50);
  }, [t]);
  let p = async (h) => {
    if (i || h.length !== 4) return;
    u(true);
    l("");
    try {
      if (await checkAdminCode(h)) {
        try {
          localStorage.setItem(ADMIN_CODE_KEY, h);
        } catch {}
        a("open");
      } else {
        l("That code isn't right.");
        o("");
        setTimeout(() => d.current?.focus(), 30);
      }
    } catch (b) {
      if (b.setup) a("setup");
      else l(b.message || "Couldn't check the code. Try again.");
    }
    u(false);
  };
  if (t === "open") {
    return <AdminLockContext.Provider value={{ lock: c }}>{e}</AdminLockContext.Provider>;
  }
  return (
    <div className="min-h-screen bg-gray-950 flex items-center justify-center p-6">
      <div className="w-full max-w-xs text-center">
        <div className="w-11 h-11 bg-emerald-600 rounded-sm flex items-center justify-center mx-auto mb-4">
          <FileText className="w-6 h-6 text-gray-950" />
        </div>
        <div className="font-bold text-gray-100 text-lg">UAT Collaborator</div>
        <div className="text-xs text-gray-500 mb-6">Admin</div>
        {t === "checking" ? (
          <div className="text-sm text-gray-400">Checking…</div>
        ) : t === "setup" ? (
          <div className="text-left p-3 bg-amber-950/40 border border-amber-700 rounded-sm text-xs text-amber-100 leading-relaxed">
            The admin code isn't set up in Supabase yet. Run the admin-code SQL from supabase-schema.sql in the
            Supabase SQL Editor, then reload this page.
          </div>
        ) : (
          <form
            onSubmit={(h) => {
              h.preventDefault();
              p(r);
            }}
          >
            <label htmlFor="admin-code" className="block text-sm text-gray-300 mb-3">
              Enter the 4-digit admin code
            </label>
            <input
              id="admin-code"
              ref={d}
              value={r}
              onChange={(h) => {
                let b = h.target.value.replace(/\D/g, "").slice(0, 4);
                o(b);
                l("");
                if (b.length === 4) p(b);
              }}
              inputMode="numeric"
              autoComplete="off"
              pattern="[0-9]*"
              maxLength={4}
              disabled={i}
              aria-invalid={!!s}
              className={`w-40 mx-auto block text-center font-mono text-2xl tracking-[0.6em] pl-[0.6em] py-2.5 bg-gray-900 border text-gray-100 rounded-sm focus:outline-none focus:ring-2 focus:ring-emerald-500 ${s ? "border-red-600" : "border-gray-700"}`}
              placeholder="••••"
            />
            <div className="h-5 mt-2 text-xs">
              {i ? (
                <span className="text-gray-400">Checking…</span>
              ) : s ? (
                <span className="text-red-300">{s}</span>
              ) : null}
            </div>
          </form>
        )}
      </div>
    </div>
  );
}
function AdminLockButton() {
  let e = useContext(AdminLockContext);
  if (!e) return null;
  return (
    <button
      onClick={e.lock}
      className="flex items-center gap-1.5 px-3 py-2 text-sm text-gray-400 border border-gray-700 rounded-sm hover:text-gray-100 hover:bg-gray-800"
      title="Lock the admin page on this device"
    >
      <Lock className="w-4 h-4" /> Lock
    </button>
  );
}
function AdminPortal() {
  let [e, t] = useState("list");
  let [a, r] = useState([]);
  let [o, s] = useState({});
  let [l, i] = useState(true);
  let [u, d] = useState("");
  let [c, p] = useState(null);
  let [h, b] = useState(null);
  let [_, S] = useState(0);
  useEffect(() => {
    if (e !== "list") {
      return;
    }
    let I = false;
    i(true);
    d("");
    (async () => {
      let { data: x, error: g } = await supabase
        .from("sessions")
        .select("*")
        .order("created_at", {
          ascending: false,
        });
      if (!g) x = await withSecrets(x || []);
      if (!I) {
        if (g) {
          d(g.message);
        } else {
          r(x || []);
        }
        i(false);
      }
    })();
    return () => {
      I = true;
    };
  }, [e, _]);
  useEffect(() => {
    if (e !== "list" || a.length === 0) {
      return;
    }
    let I = false;
    (async () => {
      let x = a.map((w) => w.id);
      let [g, v] = await Promise.all([
        supabase.from("test_cases").select("id, session_id, removed_at").in("session_id", x),
        supabase.from("findings").select("session_id, status, test_case_id").in("session_id", x),
      ]);
      if (g.error) {
        // Database without the removed_at column yet.
        g = await supabase.from("test_cases").select("id, session_id").in("session_id", x);
      }
      if (I) {
        return;
      }
      let k = {};
      let rm = new Set();
      (g.data || []).forEach((w) => {
        if (w.removed_at) {
          rm.add(w.id);
          return;
        }
        k[w.session_id] = (k[w.session_id] || 0) + 1;
      });
      // Each tester has their own row per test, so count each test once:
      // tested = at least one tester has a result, failed = at least one tester failed it.
      let C = {};
      let m = {};
      let seenT = new Set();
      let seenF = new Set();
      (v.data || []).forEach((w) => {
        if (rm.has(w.test_case_id)) {
          return;
        }
        let T = w.status || "Not Tested";
        if (T !== "Not Tested" && !seenT.has(w.test_case_id)) {
          seenT.add(w.test_case_id);
          C[w.session_id] = (C[w.session_id] || 0) + 1;
        }
        if (isFailureStatus(T) && !seenF.has(w.test_case_id)) {
          seenF.add(w.test_case_id);
          m[w.session_id] = (m[w.session_id] || 0) + 1;
        }
      });
      let f = {};
      x.forEach((w) => {
        f[w] = {
          total: k[w] || 0,
          tested: C[w] || 0,
          failed: m[w] || 0,
          loaded: true,
        };
      });
      s(f);
    })();
    return () => {
      I = true;
    };
  }, [e, a]);
  if (e === "create") {
    return (
      <CreateSessionWizard
        onCancel={() => t("list")}
        onCreated={(I) => {
          p(I);
          t("created");
        }}
      />
    );
  } else if (e === "created" && c) {
    return <SessionCreatedScreen session={c} onDone={() => t("list")} />;
  } else {
    return (
      <div className="min-h-screen bg-gray-950 flex flex-col">
        <header className="px-8 py-5 border-b border-gray-800 bg-gray-950/60 backdrop-blur">
          <div className="max-w-7xl mx-auto flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="w-9 h-9 bg-emerald-600 rounded-sm flex items-center justify-center">
                <FileText className="w-5 h-5 text-gray-950" />
              </div>
              <div>
                <div className="font-bold text-gray-100 leading-tight">UAT Collaborator</div>
                <div className="text-[11px] text-gray-500 leading-tight">Admin</div>
              </div>
            </div>
            <div className="flex items-center gap-2">
              <AdminThemeButton />
              <AdminLockButton />
              <button
                onClick={() => t("create")}
                className="flex items-center gap-2 px-3 py-2 bg-emerald-600 text-gray-950 text-sm font-medium rounded-sm hover:bg-emerald-500"
              >
                <Plus className="w-4 h-4" /> New session
              </button>
            </div>
          </div>
        </header>
        <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-8 py-8">
          {l ? (
            <div className="py-12 text-center text-gray-500 text-sm">Loading…</div>
          ) : u ? (
            <div className="p-4 bg-red-950/40 border border-red-800 rounded-sm text-sm text-red-300">
              <strong>Could not load sessions:</strong> {u}
              <div className="mt-2 text-xs text-red-300/80">
                If this is the first time running the app, you may need to run the schema SQL in Supabase
                first.
              </div>
            </div>
          ) : a.length === 0 ? (
            <div className="py-16 text-center border border-dashed border-gray-800 rounded-sm">
              <div className="text-gray-400 text-sm mb-4">No sessions yet.</div>
              <button
                onClick={() => t("create")}
                className="inline-flex items-center gap-2 px-4 py-2 bg-emerald-600 text-gray-950 text-sm font-medium rounded-sm hover:bg-emerald-500"
              >
                <Plus className="w-4 h-4" /> Create your first session
              </button>
            </div>
          ) : (
            (() => {
              // Two columns: the session list on the left, the selected session's settings on the right.
              let sel = a.find((I) => I.id === h) || a[0];
              return (
                <div className="grid grid-cols-1 lg:grid-cols-[minmax(280px,360px)_minmax(0,1fr)] gap-6 items-start">
                  <div className="lg:sticky lg:top-6">
                    <h2 className="text-lg font-semibold text-gray-100">Sessions</h2>
                    <p className="text-xs text-gray-500 mt-0.5 mb-3">Each session is one UAT campaign with its own test cases, testers and developers.</p>
                    <div className="flex flex-col gap-1.5">
                      {a.map((I) => (
                        <SessionListItem session={I} progress={o[I.id]} selected={I.id === sel.id} onSelect={() => b(I.id)} key={I.id} />
                      ))}
                    </div>
                  </div>
                  <SessionEditor session={sel} progress={o[sel.id]} onSaved={() => S((I) => I + 1)} key={sel.id} />
                </div>
              );
            })()
          )}
        </main>
      </div>
    );
  }
}
// Left-hand list item: name, age, people, progress. Click to show its settings on the right.
function SessionListItem({ session: e, progress: t, selected, onSelect }) {
  let u = t || { total: 0, tested: 0, failed: 0, loaded: false };
  let l = (e.testers || []).length;
  let i = (e.developers || []).length;
  return (
    <button
      onClick={onSelect}
      aria-current={selected ? "true" : undefined}
      className={`w-full text-left px-3.5 py-3 border rounded-sm transition-colors ${selected ? "bg-gray-800 border-gray-600" : "bg-gray-900/60 border-gray-800 hover:border-gray-700"}`}
    >
      <div className={`text-sm truncate ${selected ? "font-semibold text-gray-100" : "font-medium text-gray-200"}`}>{e.name}</div>
      <div className="text-xs text-gray-500 mt-0.5 flex flex-wrap items-center gap-x-1.5">
        <span title={e.created_at ? new Date(e.created_at).toLocaleString() : ""}>{e.created_at ? timeAgo(e.created_at) : ""}</span>
        <span className="text-gray-700">·</span>
        <span>
          {l} tester{l === 1 ? "" : "s"}, {i} dev{i === 1 ? "" : "s"}
        </span>
      </div>
      {u.loaded && u.total > 0 && (
        <div className="mt-2">
          <div className="h-1 rounded-full bg-gray-800 overflow-hidden">
            <div className="h-full bg-gray-400" style={{ width: `${Math.round((u.tested / u.total) * 100)}%` }} />
          </div>
          <div className="mt-1 text-[11px] text-gray-500">
            <span className="text-gray-300">{u.tested}</span>/{u.total} tested
            {u.failed > 0 && <span className="text-red-400"> · {u.failed} failed</span>}
          </div>
        </div>
      )}
    </button>
  );
}
// Import from a Google Sheets link. Only works for sheets shared as "Anyone with the link can view".
// The download goes through the "fetch-sheet" Supabase Edge Function (Google blocks direct browser downloads).
var looksLikeSheetLink = (e) => /docs\.google\.com\/spreadsheets\/(?:u\/\d+\/)?d\/[a-zA-Z0-9_-]{20,}/.test(String(e || ""));
var fetchSheetFromLink = async (e) => {
  let t;
  try {
    t = await fetch(`${SUPABASE_URL}/functions/v1/fetch-sheet`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        apikey: SUPABASE_KEY,
      },
      body: JSON.stringify({
        url: e,
      }),
    });
  } catch (r) {
    throw new Error("Couldn't reach the sheet importer. Check your connection, or that the fetch-sheet function is set up in Supabase.");
  }
  if (!t.ok) {
    let r = await t.json().catch(() => ({}));
    let o = r.error || r.message || r.msg || "";
    if (/function was not found|not_found/i.test(`${r.code || ""} ${o}`) && !r.error) {
      throw new Error("Link import isn't set up yet: the fetch-sheet function hasn't been added in Supabase.");
    }
    if (t.status === 401 && !r.error) {
      throw new Error("Link import is blocked by a setting: turn off \"Verify JWT\" on the fetch-sheet function in Supabase.");
    }
    throw new Error(o || `Import failed (${t.status}).`);
  }
  let a = await t.arrayBuffer();
  let r = "Google Sheet.xlsx";
  try {
    r = decodeURIComponent(t.headers.get("X-File-Name") || r);
  } catch (o) {}
  if (!/\.xlsx$/i.test(r)) r += ".xlsx";
  return {
    name: r,
    arrayBuffer: async () => a,
  };
};
function SheetLinkImport({ onFile: e, disabled: t }) {
  let [a, r] = useState("");
  let [o, s] = useState(false);
  let [l, i] = useState("");
  let u = async () => {
    let d = a.trim();
    if (!d || o) return;
    if (!looksLikeSheetLink(d)) {
      i("Paste a link that starts with https://docs.google.com/spreadsheets/…");
      return;
    }
    s(true);
    i("");
    try {
      let c = await fetchSheetFromLink(d);
      await e(c, d);
      r("");
    } catch (c) {
      i(c.message || "Import failed");
    }
    s(false);
  };
  return (
    <div className="mt-2">
      <div className="flex items-center gap-2 text-[11px] text-gray-500 mb-1.5">
        <span className="h-px flex-1 bg-gray-800" />
        or import from a Google Sheets link
        <span className="h-px flex-1 bg-gray-800" />
      </div>
      <div className="flex gap-2">
        <input
          type="url"
          value={a}
          onChange={(d) => {
            r(d.target.value);
            i("");
          }}
          onKeyDown={(d) => {
            if (d.key === "Enter") {
              d.preventDefault();
              u();
            }
          }}
          disabled={t || o}
          placeholder="https://docs.google.com/spreadsheets/d/…"
          autoCapitalize="off"
          autoComplete="off"
          spellCheck="false"
          className="flex-1 min-w-0 px-3 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-sm focus:outline-none focus:border-emerald-500"
        />
        <button
          onClick={u}
          disabled={t || o || !a.trim()}
          className="flex-shrink-0 px-3 py-1.5 text-xs font-medium bg-emerald-600 text-gray-950 rounded-sm hover:bg-emerald-500 disabled:bg-gray-800 disabled:text-gray-500"
        >
          {o ? "Fetching…" : "Import"}
        </button>
      </div>
      {l ? (
        <div className="text-[11px] text-red-300 mt-1.5">{l}</div>
      ) : (
        <div className="text-[11px] text-gray-500 mt-1.5">
          Only for sheets shared as "Anyone with the link can view". Private sheets: download as .xlsx and drop it
          above.
        </div>
      )}
    </div>
  );
}
// ---------------------------------------------------------------------------
// Sample files: admins attach files (e.g. a zip) to a session; testers download them.
// Files live in the public "session-files" storage bucket under <session id>/,
// and the list is kept in sessions.sample_files.
// ---------------------------------------------------------------------------
var SAMPLE_BUCKET = "session-files";
var SAMPLE_MAX_BYTES = 50 * 1024 * 1024;
var SAMPLE_SETUP_SQL = `alter table sessions add column if not exists sample_files jsonb default '[]'::jsonb;

insert into storage.buckets (id, name, public, file_size_limit)
values ('session-files', 'session-files', true, 52428800)
on conflict (id) do nothing;

do $$
begin
  if not exists (
    select 1 from pg_policies
    where schemaname = 'storage' and tablename = 'objects'
      and policyname = 'session-files anon insert'
  ) then
    create policy "session-files anon insert"
    on storage.objects for insert
    to anon
    with check (bucket_id = 'session-files');
  end if;
  if not exists (
    select 1 from pg_policies
    where schemaname = 'storage' and tablename = 'objects'
      and policyname = 'session-files anon delete'
  ) then
    create policy "session-files anon delete"
    on storage.objects for delete
    to anon
    using (bucket_id = 'session-files');
  end if;
end $$;`;
var formatBytes = (e) => {
  if (!e && e !== 0) return "";
  if (e < 1024) return `${e} B`;
  if (e < 1048576) return `${Math.round(e / 1024)} KB`;
  return `${(e / 1048576).toFixed(e < 10485760 ? 1 : 0)} MB`;
};
var isSampleSetupError = (e) =>
  /bucket not found|sample_files|row-level security|violates row-level/i.test(String(e?.message || e || ""));
var SAMPLE_SETUP_MESSAGE =
  "Sample files need a one-time Supabase setup. Run the SQL from the setup note (Edit session → Sample files), then try again.";
var uploadSampleFiles = async (e, t) => {
  let a = [];
  for (let r of t) {
    if (r.size > SAMPLE_MAX_BYTES) {
      throw new Error(`${r.name} is ${formatBytes(r.size)}. Files must be under 50 MB. Split the zip or leave out the largest files.`);
    }
    let o = r.name.replace(/[^a-zA-Z0-9._-]+/g, "-").replace(/-+/g, "-");
    let s = `${e}/${Date.now()}-${o}`;
    let { error: l } = await supabase.storage.from(SAMPLE_BUCKET).upload(s, r, {
      contentType: r.type || "application/octet-stream",
      upsert: false,
    });
    if (l) {
      throw isSampleSetupError(l) ? new Error(SAMPLE_SETUP_MESSAGE) : l;
    }
    let {
      data: { publicUrl: i },
    } = supabase.storage.from(SAMPLE_BUCKET).getPublicUrl(s, {
      download: r.name,
    });
    a.push({
      path: s,
      name: r.name,
      size: r.size,
      url: i,
      uploaded_at: new Date().toISOString(),
    });
  }
  return a;
};
function SampleFileRow({ file: e, onRemove: t, removing: a }) {
  return (
    <div className="flex items-center gap-2 px-2.5 py-1.5 bg-gray-800/60 border border-gray-700 rounded-sm text-xs">
      <Paperclip className="w-3.5 h-3.5 text-gray-500 flex-shrink-0" />
      <span className="flex-1 min-w-0 truncate text-gray-200" title={e.name}>
        {e.name}
      </span>
      <span className="text-gray-500 flex-shrink-0">{formatBytes(e.size)}</span>
      {e.url && (
        <a href={e.url} className="text-gray-400 hover:text-gray-100 flex-shrink-0" title="Download">
          <Download className="w-3.5 h-3.5" />
        </a>
      )}
      {t && (
        <button
          onClick={t}
          disabled={a}
          className="text-gray-500 hover:text-red-300 disabled:opacity-40 flex-shrink-0"
          title="Remove"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      )}
    </div>
  );
}
// Wizard: files are only uploaded when the session is created.
function SampleFilesPicker({ files: e, setFiles: t }) {
  let a = useRef(null);
  let [r, o] = useState("");
  let s = (l) => {
    let i = Array.from(l || []);
    let u = i.filter((d) => d.size > SAMPLE_MAX_BYTES);
    o(u.length ? `${u.map((d) => d.name).join(", ")} ${u.length === 1 ? "is" : "are"} over 50 MB and can't be added.` : "");
    t([...e, ...i.filter((d) => d.size <= SAMPLE_MAX_BYTES)]);
  };
  return (
    <div>
      <div className="flex items-baseline justify-between mb-1.5">
        <label className="block text-xs font-medium text-gray-400">
          Sample files for testers <span className="normal-case font-normal text-gray-500">(optional)</span>
        </label>
      </div>
      {e.length > 0 && (
        <div className="space-y-1 mb-2">
          {e.map((l, i) => (
            <SampleFileRow file={l} key={i} onRemove={() => t(e.filter((u, d) => d !== i))} />
          ))}
        </div>
      )}
      <button
        type="button"
        onClick={() => a.current?.click()}
        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-gray-200 bg-gray-800 hover:bg-gray-700 border border-gray-700 rounded-sm transition-colors"
      >
        <Paperclip className="w-3.5 h-3.5" /> {e.length ? "Add more files" : "Attach files"}
      </button>
      <input
        ref={a}
        type="file"
        multiple
        onChange={(l) => {
          s(l.target.files);
          l.target.value = "";
        }}
        className="hidden"
      />
      <div className="text-[11px] text-gray-500 mt-1.5">
        Files testers need, e.g. a zipped sample-files folder. Up to 50 MB each. Testers get a download prompt when
        they open the session.
      </div>
      {r && <div className="text-[11px] text-red-300 mt-1">{r}</div>}
    </div>
  );
}
// Edit session: files upload/remove immediately.
function SampleFilesManager({ session: e }) {
  let [t, a] = useState(null);
  let [r, o] = useState(false);
  let [s, l] = useState("");
  let [i, u] = useState(null);
  let [d, c] = useState(false);
  let p = useRef(null);
  useEffect(() => {
    let b = false;
    (async () => {
      let { data: _, error: S } = await supabase.from("sessions").select("sample_files").eq("id", e.id).single();
      if (b) return;
      if (S) {
        a([]);
        if (isSampleSetupError(S)) c(true);
      } else {
        a(_?.sample_files || []);
      }
    })();
    return () => {
      b = true;
    };
  }, [e.id]);
  let h = async (b) => {
    let { error: _ } = await supabase.from("sessions").update({ sample_files: b }).eq("id", e.id);
    if (_) throw isSampleSetupError(_) ? new Error(SAMPLE_SETUP_MESSAGE) : _;
    a(b);
  };
  let b = async (_) => {
    let S = Array.from(_ || []);
    if (!S.length) return;
    o(true);
    l("");
    try {
      let I = await uploadSampleFiles(e.id, S);
      await h([...(t || []), ...I]);
    } catch (I) {
      l(I.message || "Upload failed");
      if (/one-time Supabase setup/.test(I.message || "")) c(true);
    }
    o(false);
  };
  let _ = async (S) => {
    u(S.path);
    l("");
    try {
      await h((t || []).filter((I) => I.path !== S.path));
      await supabase.storage.from(SAMPLE_BUCKET).remove([S.path]);
    } catch (I) {
      l(I.message || "Couldn't remove the file");
    }
    u(null);
  };
  return (
    <div>
      <div className="text-xs font-medium text-gray-400 mb-1.5">
        Sample files for testers{" "}
        {t && t.length > 0 && <span className="normal-case font-normal text-gray-500">({t.length})</span>}
      </div>
      {d && (
        <div className="mb-2 p-3 bg-amber-950/40 border border-amber-700 rounded-sm text-xs text-amber-100 space-y-2">
          <div className="font-semibold">One-time Supabase setup needed</div>
          <div>In Supabase, open the SQL Editor, paste this and click Run. Then close and reopen this window.</div>
          <pre className="bg-gray-950 border border-gray-800 rounded-sm p-2 font-mono text-[10px] text-gray-200 overflow-x-auto whitespace-pre">
            {SAMPLE_SETUP_SQL}
          </pre>
        </div>
      )}
      {t === null ? (
        <div className="text-xs text-gray-500">Loading…</div>
      ) : (
        <>
          {t.length > 0 && (
            <div className="space-y-1 mb-2">
              {t.map((S) => (
                <SampleFileRow file={S} key={S.path} onRemove={() => _(S)} removing={i === S.path} />
              ))}
            </div>
          )}
          <button
            type="button"
            onClick={() => p.current?.click()}
            disabled={r}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-gray-200 bg-gray-800 hover:bg-gray-700 border border-gray-700 rounded-sm transition-colors disabled:opacity-60"
          >
            <Paperclip className="w-3.5 h-3.5" /> {r ? "Uploading…" : t.length ? "Add more files" : "Attach files"}
          </button>
          <input
            ref={p}
            type="file"
            multiple
            onChange={(S) => {
              b(S.target.files);
              S.target.value = "";
            }}
            className="hidden"
          />
          <div className="text-[11px] text-gray-500 mt-1.5">
            Saved straight away. Up to 50 MB each, e.g. a zipped sample-files folder.
          </div>
        </>
      )}
      {s && <div className="text-[11px] text-red-300 mt-1">{s}</div>}
    </div>
  );
}
var linkifyText = (e) =>
  String(e)
    .split(/(https?:\/\/[^\s<>"')]+)/g)
    .map((t, a) =>
      a % 2 === 1 ? (
        <a
          key={a}
          href={t}
          target="_blank"
          rel="noopener noreferrer"
          className="text-sky-300 underline decoration-sky-700 underline-offset-2 break-all hover:text-sky-200"
        >
          {t}
        </a>
      ) : (
        <Fragment key={a}>{t}</Fragment>
      ),
    );
function ReadmeContent({ text: e }) {
  let t = String(e || "").split("\n");
  let a = [];
  let r = [];
  let o = () => {
    if (r.length) {
      a.push(
        <dl className="divide-y divide-gray-800 border border-gray-800 rounded-sm" key={`dl${a.length}`}>
          {r.map((s, l) => (
            <div className="px-3 py-2" key={l}>
              <dt className="text-xs font-semibold text-gray-100">{linkifyText(s[0])}</dt>
              <dd className="text-xs text-gray-400 mt-0.5 leading-relaxed">{linkifyText(s[1])}</dd>
            </div>
          ))}
        </dl>,
      );
      r = [];
    }
  };
  t.forEach((s, l) => {
    let i = s.trim();
    let u = i.indexOf(" :: ");
    if (u > 0) {
      r.push([i.slice(0, u), i.slice(u + 4)]);
      return;
    }
    o();
    if (!i) return;
    if (i.startsWith("## ")) {
      a.push(
        <h3 className="text-xs font-semibold text-amber-300 pt-3" key={l}>
          {i.slice(3)}
        </h3>,
      );
    } else if (i.startsWith("# ")) {
      a.push(
        <h2 className="text-base font-bold text-gray-100" key={l}>
          {i.slice(2)}
        </h2>,
      );
    } else {
      a.push(
        <p className="text-sm text-gray-300 leading-relaxed" key={l}>
          {linkifyText(i)}
        </p>,
      );
    }
  });
  o();
  return <div className="space-y-2.5">{a}</div>;
}
// Tester portal: full-height side panel prompting testers to download the session's sample files.
var ALREADY_COMPRESSED = /\.(zip|png|jpe?g|gif|webp|pdf|xlsx|xls|docx|pptx|mp4|mov|gz|7z|rar)$/i;
var downloadBlob = (e, t) => {
  let a = URL.createObjectURL(e);
  let r = document.createElement("a");
  r.href = a;
  r.download = t;
  document.body.appendChild(r);
  r.click();
  r.remove();
  setTimeout(() => URL.revokeObjectURL(a), 4000);
};
// Right rail button label: pops out to the left on hover (desktop), in place of a browser-style tooltip.
function RailLabel({ children }) {
  return (
    <span className="pointer-events-none absolute right-full mr-2.5 top-1/2 -translate-y-1/2 whitespace-nowrap px-2 py-1 rounded-sm bg-gray-950 border border-gray-700 text-xs font-medium text-gray-100 shadow-lg opacity-0 translate-x-1 transition-all duration-150 group-hover:opacity-100 group-hover:translate-x-0 group-focus-visible:opacity-100 group-focus-visible:translate-x-0 max-sm:hidden">
      {children}
    </span>
  );
}
// ---- Phone layout (under 640px) ----
// Bottom sheet: slides up to open and down to close, over a dimmed backdrop. Esc or the backdrop closes it.
function BottomSheet({ open, onClose, title, desc, children }) {
  useEffect(() => {
    if (!open) return;
    let k = (ev) => ev.key === "Escape" && onClose();
    window.addEventListener("keydown", k);
    return () => window.removeEventListener("keydown", k);
  }, [open, onClose]);
  return (
    <Fragment>
      <div
        className={`fixed inset-0 z-[48] bg-black/50 transition-opacity duration-300 ${open ? "opacity-100" : "opacity-0 pointer-events-none"}`}
        onClick={onClose}
        aria-hidden="true"
      />
      <div
        role="dialog"
        aria-label={title}
        aria-hidden={!open}
        className={`fixed inset-x-0 bottom-0 z-[49] max-h-[85dvh] flex flex-col bg-gray-900 border-t border-gray-700 rounded-t-[6px] shadow-2xl transition-transform duration-300 ease-out ${open ? "translate-y-0" : "translate-y-full pointer-events-none"}`}
      >
        <div className="flex-shrink-0 pt-2 pb-1">
          <div className="w-9 h-1 rounded-full bg-gray-700 mx-auto" />
        </div>
        {title && (
          <div className="flex-shrink-0 flex items-start gap-3 px-4 pt-1 pb-3 border-b border-gray-800">
            <div className="flex-1 min-w-0">
              <div className="text-base font-semibold text-gray-100">{title}</div>
              {desc && <div className="text-xs text-gray-500">{desc}</div>}
            </div>
            <button onClick={onClose} className="p-1 text-gray-500 hover:text-gray-200" aria-label="Close">
              <X className="w-5 h-5" />
            </button>
          </div>
        )}
        <div className="flex-1 overflow-y-auto pb-[env(safe-area-inset-bottom)]">{children}</div>
      </div>
    </Fragment>
  );
}
// Phone top bar: list, test position (tap to search for a test), whose results, previous / next, More.
function PhoneTopBar({ testId, pos, total, viewing, onList, onJump, onPrev, onNext, onPickTester, onMore, moreDot }) {
  let ib = "w-9 h-9 flex items-center justify-center rounded-sm border border-gray-800 text-gray-300 active:bg-gray-800 disabled:opacity-40";
  return (
    <div className="flex-shrink-0 flex items-center gap-1.5 px-2 py-1.5 bg-gray-900 border-b border-gray-800">
      <button onClick={onList} className={ib} aria-label="Test list">
        <List className="w-5 h-5" />
      </button>
      <div className="flex-1 min-w-0 px-1">
        <button onClick={onJump} className="flex items-center gap-1 max-w-full h-5 text-left text-xs font-mono text-gray-400" aria-label="Find a test">
          <span className="truncate">
            {testId || "—"} · {pos} of {total}
          </span>
          <Search className="w-3.5 h-3.5 flex-shrink-0" />
        </button>
        {viewing && (
          <button onClick={onPickTester} className="flex items-center gap-0.5 max-w-full h-5 text-left text-[13px] text-gray-200" aria-label="Switch tester">
            <span className="truncate">{viewing}</span>
            <ChevronDown className="w-4 h-4 flex-shrink-0 text-gray-500" />
          </button>
        )}
      </div>
      <button onClick={onPrev} disabled={!onPrev} className={ib} aria-label="Previous test">
        <ChevronUp className="w-5 h-5" />
      </button>
      <button onClick={onNext} disabled={!onNext} className={ib} aria-label="Next test">
        <ChevronDown className="w-5 h-5" />
      </button>
      <button onClick={onMore} className={`${ib} relative`} aria-label="More">
        <Ellipsis className="w-5 h-5" />
        {moreDot && <span className="absolute -top-1 -right-1 w-2.5 h-2.5 rounded-full bg-red-500 ring-2 ring-gray-900" />}
      </button>
    </div>
  );
}
// Phone: pick whose results to view (replaces the tester tabs bar).
function PhoneTesterSheet({ open, onClose, names, active, me, stats, onSelect }) {
  return (
    <BottomSheet open={open} onClose={onClose} title="Whose results" desc="Pick a tester to see their results.">
      <div className="py-1">
        {names.map((n) => {
          let st = stats[n] || { done: 0, total: 0, issues: 0 };
          let on = n === active;
          return (
            <button
              key={n}
              onClick={() => {
                onSelect(n);
                onClose();
              }}
              className={`w-full flex items-center gap-3 px-4 py-3 text-left ${on ? "bg-gray-800" : "active:bg-gray-800"}`}
            >
              <span className={`flex-1 text-[15px] ${on ? "font-semibold text-gray-100" : "text-gray-200"}`}>
                {n} {n === me && <span className="text-gray-500 font-normal">(you)</span>}
              </span>
              <span className="text-xs tabular-nums text-gray-400">
                {st.done}/{st.total}
              </span>
              {st.issues > 0 && <span className="min-w-[18px] h-[18px] px-1 rounded-sm bg-red-500 text-white text-[11px] font-bold flex items-center justify-center">{st.issues}</span>}
              {on && <Check className="w-4 h-4 text-gray-100" />}
            </button>
          );
        })}
      </div>
    </BottomSheet>
  );
}
// Phone: the More sheet (Pings, Read me, Sample files, About, Test Overview, Options).
function PhoneMoreSheet({ open, onClose, attention, hasReadme, hasFiles, overviewUrl, onOpen, onOptions, onOther = null, otherCount = 0, onChat = null, chatUnread = false }) {
  let tile = "relative flex flex-col items-center justify-center gap-1.5 h-20 rounded-sm border border-gray-800 text-[13px] text-gray-200 active:bg-gray-800";
  let dot = <span className="absolute top-2 right-2 w-2 h-2 rounded-full bg-gray-100" />;
  let go = (k) => {
    onClose();
    setTimeout(() => onOpen(k), 120);
  };
  return (
    <BottomSheet open={open} onClose={onClose} title="More">
      <div className="grid grid-cols-3 gap-2 p-4">
        <button className={tile} onClick={() => go("pings")}>
          <Bell className="w-5 h-5" />
          Pings
          {attention.unread > 0 && (
            <span className="absolute top-1.5 right-1.5 min-w-[18px] h-[18px] px-1 rounded-sm bg-red-500 text-white text-[11px] font-bold flex items-center justify-center">{attention.unread}</span>
          )}
        </button>
        {onChat && (
          <button
            className={tile}
            onClick={() => {
              onClose();
              setTimeout(onChat, 120);
            }}
          >
            <MessageSquare className="w-5 h-5" />
            Discussion
            {chatUnread && <span className="absolute top-2 right-2 w-2 h-2 rounded-full bg-red-500" />}
          </button>
        )}
        {hasReadme && (
          <button className={tile} onClick={() => go("readme")}>
            <BookOpen className="w-5 h-5" />
            Read me
            {attention.readme && dot}
          </button>
        )}
        {hasFiles && (
          <button className={tile} onClick={() => go("files")}>
            <Paperclip className="w-5 h-5" />
            Sample files
            {attention.files && <span className="absolute top-2 right-2 w-2 h-2 rounded-full bg-red-500" />}
          </button>
        )}
        {onOther && (
          <button
            className={tile}
            onClick={() => {
              onClose();
              onOther();
            }}
          >
            <FileText className="w-5 h-5" />
            Other findings
            {otherCount > 0 && <span className="absolute top-1.5 right-2 text-[11px] text-gray-400 tabular-nums">{otherCount}</span>}
          </button>
        )}
        <button className={tile} onClick={() => go("about")}>
          <Info className="w-5 h-5" />
          About
        </button>
        {overviewUrl ? (
          <a className={tile} href={overviewUrl} target="_blank" rel="noopener noreferrer" onClick={onClose}>
            <Globe className="w-5 h-5" />
            Test Overview
          </a>
        ) : (
          <div className={`${tile} text-gray-600`} title="Turned off by your admin">
            <Globe className="w-5 h-5" />
            Overview off
          </div>
        )}
        <button
          className={tile}
          onClick={() => {
            onClose();
            setTimeout(onOptions, 120);
          }}
        >
          <SlidersHorizontal className="w-5 h-5" />
          Options
        </button>
      </div>
    </BottomSheet>
  );
}
// Phone: the test's title, labels and "Last edit · Saved", at the top of the scrolling content, with the ⋯ test menu.
// Phone: status buttons in a row at the bottom, within thumb reach. Tapping the current one clears it.
function PhoneActionBar({ options }) {
  return (
    <div className="flex-shrink-0 grid gap-1.5 px-2 pt-2 pb-[max(8px,env(safe-area-inset-bottom))] bg-gray-900 border-t border-gray-800" style={{ gridTemplateColumns: `repeat(${options.length}, minmax(0, 1fr))` }}>
      {options.map((o) => {
        let Icon = o.icon;
        return (
          <button
            key={o.key}
            onClick={o.onClick}
            aria-pressed={o.on}
            className={`h-11 flex flex-col items-center justify-center gap-0.5 rounded-sm border text-[12px] leading-none transition-colors ${o.on ? `${o.onCls} font-medium` : "border-gray-800 text-gray-300 active:bg-gray-800"}`}
          >
            <Icon className={`w-4 h-4 ${o.on ? "" : o.ic || ""}`} />
            {o.label}
          </button>
        );
      })}
    </div>
  );
}
function PhoneTitle({ tc, meta, menu }) {
  return (
    <div className="mb-4">
      <div className="flex items-start gap-2">
        <div className="flex-1 min-w-0">
          <TestCrumb tc={tc} />
          <h1 className="mt-0.5 text-lg font-semibold leading-snug text-gray-100">{tc.title || "Untitled"}</h1>
        </div>
        {menu}
      </div>
      {meta && <div className="mt-1 flex items-center gap-x-3 gap-y-1 flex-wrap text-xs text-gray-500">{meta}</div>}
    </div>
  );
}
// Desktop: phone-sized preview of a page from the site under test, shown in place of the test list.
// Opened by clicking a path chip (which also opens the page in a new tab).
function PreviewPanel({ url, onClose, onNavigate }) {
  let [device, setDevice] = useState("phone");
  let [addr, setAddr] = useState(url);
  let [frameKey, setFrameKey] = useState(0);
  useEffect(() => setAddr(url), [url]);
  let frameW = device === "phone" ? 390 : 768;
  let go = () => {
    let v = addr.trim();
    if (!v) return;
    if (!/^https?:\/\//i.test(v)) v = "https://" + v.replace(/^\/+/, "");
    onNavigate(v);
  };
  let ib = "w-8 h-8 flex items-center justify-center rounded-sm text-gray-400 hover:bg-gray-800 hover:text-gray-100";
  return (
    <aside className="flex-shrink-0 flex flex-col bg-gray-900 border-r border-gray-800" style={{ width: frameW + 40 }} aria-label="Page preview">
      <div className="flex-shrink-0 flex items-center gap-1 px-2 py-2 border-b border-gray-800">
        <button onClick={onClose} className="h-8 px-2 inline-flex items-center gap-1 rounded-sm text-xs text-gray-300 hover:bg-gray-800 hover:text-gray-100" title="Back to the test list">
          <ArrowLeft className="w-4 h-4" /> Test list
        </button>
        <div className="flex-1" />
        <div className="flex bg-gray-800 p-0.5 rounded-sm text-[11px]" role="group" aria-label="Preview width">
          {[
            ["phone", "Phone"],
            ["tablet", "Tablet"],
          ].map(([k, l]) => (
            <button key={k} onClick={() => setDevice(k)} aria-pressed={device === k} className={`px-2 h-7 rounded-sm ${device === k ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}>
              {l}
            </button>
          ))}
        </div>
        <button onClick={() => setFrameKey((x) => x + 1)} className={ib} title="Reload" aria-label="Reload">
          <RefreshCw className="w-4 h-4" />
        </button>
        <a href={url} target="_blank" rel="noopener noreferrer" className={ib} title="Open in new tab" aria-label="Open in new tab">
          <ExternalLink className="w-4 h-4" />
        </a>
        <button onClick={onClose} className={ib} title="Close preview" aria-label="Close preview">
          <X className="w-4 h-4" />
        </button>
      </div>
      <div className="flex-shrink-0 px-2 py-2 border-b border-gray-800">
        <input
          value={addr}
          onChange={(ev) => setAddr(ev.target.value)}
          onKeyDown={(ev) => ev.key === "Enter" && go()}
          onBlur={() => setAddr(url)}
          spellCheck="false"
          autoCapitalize="off"
          className="w-full h-8 px-2.5 bg-gray-950 border border-gray-800 rounded-sm text-xs font-mono text-gray-300 focus:outline-none focus:border-gray-600"
          aria-label="Address"
        />
      </div>
      <div className="flex-1 min-h-0 overflow-auto flex justify-center bg-gray-950 py-3">
        <iframe
          key={`${url}#${frameKey}`}
          src={url}
          aria-label="Page preview"
          className="h-full bg-white border border-gray-800 rounded-sm"
          style={{ width: frameW, minHeight: 480 }}
          referrerPolicy="no-referrer-when-downgrade"
        />
      </div>
      <div className="flex-shrink-0 px-3 py-2 border-t border-gray-800 text-[11px] text-gray-500 leading-relaxed">
        Blank or “refused to connect”? The site may not allow previews, or may need you to sign in here. Use the tab that just opened instead.
      </div>
    </aside>
  );
}
// Sample files: a small thumbnail for each file. Images show the picture itself; other files show their type.
var IMG_EXT = /\.(png|jpe?g|gif|webp|avif|bmp|svg)$/i;
function FileThumb({ file }) {
  let [broken, setBroken] = useState(false);
  let name = String(file?.name || file?.path || "");
  let isImg = (String(file?.type || "").startsWith("image/") || IMG_EXT.test(name)) && file?.url && !broken;
  let ext = (name.match(/\.([a-z0-9]{1,5})$/i) || [])[1] || "file";
  if (isImg)
    return (
      <img
        src={file.url}
        alt=""
        loading="lazy"
        onError={() => setBroken(true)}
        className="w-11 h-11 flex-shrink-0 rounded-sm object-cover bg-gray-950 border border-gray-700"
      />
    );
  return (
    <span className="w-11 h-11 flex-shrink-0 rounded-sm bg-gray-950 border border-gray-700 flex flex-col items-center justify-center gap-0.5 text-gray-400">
      <FileText className="w-4 h-4" />
      <span className="text-[9px] font-mono font-semibold uppercase leading-none text-gray-300">{ext.slice(0, 4)}</span>
    </span>
  );
}
function TesterSampleFilesBar({ sessionId: e, sessionName: t, myName: n, role = "tester", testCases = [], onOpenPing = () => {}, overviewUrl = undefined, lowered = false, phone = false, openRequest = null, onRequestHandled = () => {}, onAttention = () => {}, onOptions = null, chat = null }) {
  let isDevBar = role === "developer";
  // ---- Pings for me (bell) ----
  let [pings, setPings] = useState([]);
  let [pingState, setPingState] = useState("loading");
  let [pingsOpen, setPingsOpen] = useState(false);
  let pingsPanelRef = useRef(null);
  let meLower = String(n || "").toLowerCase();
  useEffect(() => {
    if (!supabase || !e || !n) return;
    let dead = false;
    (async () => {
      let { data, error } = await supabase
        .from("pings")
        .select("*")
        .eq("session_id", e)
        .ilike("to_name", n)
        .order("created_at", { ascending: false })
        .limit(200);
      if (dead) return;
      if (error) {
        setPingState(isPingSetupError(error) ? "setup" : "error");
        return;
      }
      setPings((data || []).filter((r) => String(r.to_name).toLowerCase() === meLower));
      setPingState("ready");
    })();
    let ch = supabase
      .channel(`pings-${e}-${meLower}`)
      .on("postgres_changes", { event: "*", schema: "public", table: "pings", filter: `session_id=eq.${e}` }, (pl) => {
        let row = pl.new;
        if (!row || String(row.to_name || "").toLowerCase() !== meLower) return;
        setPings((r) => (r.some((o) => o.id === row.id) ? r.map((o) => (o.id === row.id ? row : o)) : [row, ...r]));
      })
      .subscribe();
    return () => {
      dead = true;
      supabase.removeChannel(ch);
    };
  }, [e, meLower]);
  let unread = pings.filter((r) => !r.read_at).length;
  // Confirmation (or failure) toast after I ping someone.
  let [pingToast, setPingToast] = useState(null);
  useEffect(() => {
    let tm;
    let h = (ev) => {
      let dt = ev.detail || {};
      setPingToast(dt);
      if (dt.setup) setPingState("setup");
      clearTimeout(tm);
      tm = setTimeout(() => setPingToast(null), dt.ok ? 3500 : 9000);
    };
    window.addEventListener("uat-ping-sent", h);
    return () => {
      window.removeEventListener("uat-ping-sent", h);
      clearTimeout(tm);
    };
  }, []);
  // A fresh ping makes the bell ring hard for a moment; while anything is unread it keeps nudging every few seconds.
  let [ringBurst, setRingBurst] = useState(0);
  let prevUnread = useRef(null);
  useEffect(() => {
    if (prevUnread.current !== null && unread > prevUnread.current) setRingBurst((r) => r + 1);
    prevUnread.current = unread;
  }, [unread]);
  // Show the unread count in the browser tab too, so it's noticed from another tab.
  useEffect(() => {
    setTabTitleCount(unread);
    return () => setTabTitleCount(0);
  }, [unread]);
  let markRead = async (ids) => {
    if (!ids.length) return;
    let now = new Date().toISOString();
    setPings((r) => r.map((o) => (ids.includes(o.id) && !o.read_at ? { ...o, read_at: now } : o)));
    let { error } = await supabase.from("pings").update({ read_at: now }).in("id", ids);
    if (error) console.error("Couldn't mark pings read:", error);
  };
  let [a, r] = useState([]);
  let o = `uat-pro-samples-ack-${e}-${n}`;
  let [s, l] = useState(() => {
    try {
      return localStorage.getItem(o) === "1";
    } catch {
      return false;
    }
  });
  let [i, u] = useState(false);
  let [d, c] = useState(false);
  let [z, setZip] = useState(null);
  // The discussion panel shares this spot: opening one of these panels closes it, and vice versa.
  let chatRef = useRef(chat);
  chatRef.current = chat;
  let [zErr, setZErr] = useState("");
  let [readme, setReadme] = useState("");
  let [readmeOpen, setReadmeOpen] = useState(false);
  // About this session: what the app can show for these tests (and what the sheet didn't provide).
  let [aboutOpen, setAboutOpen] = useState(false);
  let aboutPanelRef = useRef(null);
  useEffect(() => {
    if (!aboutOpen) return;
    let h = (ev) => ev.key === "Escape" && setAboutOpen(false);
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [aboutOpen]);
  // The Read me button is green until this tester opens it once in this session.
  let readmeSeenKey = `uat-pro-readme-seen-${e}-${n}`;
  let [readmeSeen, setReadmeSeen] = useState(() => {
    try {
      return localStorage.getItem(readmeSeenKey) === "1";
    } catch {
      return false;
    }
  });
  let markReadmeSeen = () => {
    setReadmeSeen(true);
    try {
      localStorage.setItem(readmeSeenKey, "1");
    } catch {}
  };
  useEffect(() => {
    let h = false;
    (async () => {
      let { data: b, error: _ } = await supabase.from("sessions").select("readme").eq("id", e).single();
      if (!h && !_ && !isDevBar && b?.readme && b.readme.trim()) setReadme(b.readme);
    })();
    return () => {
      h = true;
    };
  }, [e]);
  useEffect(() => {
    if (!readmeOpen) return;
    let h = (b) => {
      if (b.key === "Escape") setReadmeOpen(false);
    };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [readmeOpen]);
  useEffect(() => {
    let h = false;
    (async () => {
      let { data: b, error: _ } = await supabase.from("sessions").select("sample_files").eq("id", e).single();
      if (h || _) return;
      r(b?.sample_files || []);
      // New sample files no longer open the panel by themselves: the button is highlighted with a red dot instead.
      c(true);
    })();
    return () => {
      h = true;
    };
  }, [e]);
  useEffect(() => {
    if (!i) return;
    let h = (b) => {
      if (b.key === "Escape") u(false);
    };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [i]);
  // Clicking anywhere outside an open panel (and outside the Read me / Sample files buttons) closes it.
  let readmePanelRef = useRef(null);
  let filesPanelRef = useRef(null);
  let barRef = useRef(null);
  useEffect(() => {
    if (!i && !readmeOpen && !pingsOpen && !aboutOpen) return;
    let h = (b) => {
      let tgt = b.target;
      if (barRef.current?.contains(tgt)) return;
      if (readmeOpen && !readmePanelRef.current?.contains(tgt)) setReadmeOpen(false);
      if (aboutOpen && !aboutPanelRef.current?.contains(tgt)) setAboutOpen(false);
      if (pingsOpen && !pingsPanelRef.current?.contains(tgt)) setPingsOpen(false);
      if (i && !filesPanelRef.current?.contains(tgt)) {
        u(false);
        l(true);
        try {
          localStorage.setItem(o, "1");
        } catch {}
      }
    };
    document.addEventListener("pointerdown", h);
    return () => document.removeEventListener("pointerdown", h);
  }, [i, readmeOpen, pingsOpen, aboutOpen, o]);
  useEffect(() => {
    if (!pingsOpen) return;
    let h = (b) => b.key === "Escape" && setPingsOpen(false);
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [pingsOpen]);
  let hasFiles = !isDevBar && d && a.length > 0;
  let filesOpen = hasFiles && i;
  let [optionsActive, setOptionsActive] = useState(false);
  useEffect(() => {
    let h = (ev) => setOptionsActive(!!ev.detail);
    window.addEventListener("uat-options-state", h);
    return () => window.removeEventListener("uat-options-state", h);
  }, []);
  // Only one side panel at a time: opening Pings / Read me / Sample files / About closes Options.
  useEffect(() => {
    if (pingsOpen || readmeOpen || i || aboutOpen) window.dispatchEvent(new Event("uat-close-options"));
  }, [pingsOpen, readmeOpen, i, aboutOpen]);
  // First visit: a speech bubble pointing at Read me / Sample files. Goes away with "Got it", or once
  // the tester opens either one. Remembered per session and person.
  let coachKey = `uat-pro-coach-${e}-${n}`;
  let [coachDone, setCoachDone] = useState(() => {
    try {
      return localStorage.getItem(coachKey) === "1";
    } catch {
      return false;
    }
  });
  let dismissCoach = () => {
    setCoachDone(true);
    try {
      localStorage.setItem(coachKey, "1");
    } catch {}
  };
  let coachWaiting = (!!readme && !readmeSeen) || (hasFiles && !s);
  useEffect(() => {
    if (!coachDone && (readmeOpen || i)) dismissCoach();
  }, [readmeOpen, i]);
  let showCoach = !isDevBar && !coachDone && coachWaiting && (!!readme || hasFiles) && !readmeOpen && !i && !pingsOpen && !aboutOpen;
  let coachText =
    readme && hasFiles
      ? "New here? Open the Read me for details about these tests, and download the sample files you’ll need."
      : readme
        ? "New here? Open the Read me for details about these tests before you start."
        : "New here? Download the sample files you’ll need for these tests.";
  let coachBubble = (side) => (
    <div
      role="status"
      className={`uat-coach w-64 p-3 rounded-sm bg-gray-100 text-gray-950 shadow-2xl text-[13px] leading-snug ${side === "left" ? "absolute right-full mr-3 top-1/2 -translate-y-1/2" : "fixed top-[54px] right-2 z-[46]"}`}
    >
      <span
        className={`absolute w-2.5 h-2.5 bg-gray-100 rotate-45 ${side === "left" ? "-right-1 top-1/2 -translate-y-1/2" : "-top-1 right-4"}`}
        aria-hidden="true"
      />
      <div className="relative">
        {coachText}
        {side === "top" && <span className="text-gray-600"> Tap ⋯ to find them.</span>}
        <div className="mt-2 flex justify-end">
          <button onClick={dismissCoach} className="px-2.5 py-1 rounded-sm bg-gray-950 text-gray-100 text-xs font-medium hover:bg-gray-800">
            Got it
          </button>
        </div>
      </div>
    </div>
  );
  // Phone: panels are opened from the More sheet, and what's waiting is reported back for its dot.
  useEffect(() => {
    if (!openRequest) return;
    u(false);
    setPingsOpen(false);
    setReadmeOpen(false);
    setAboutOpen(false);
    if (openRequest === "pings") setPingsOpen(true);
    if (openRequest === "readme") {
      setReadmeOpen(true);
      markReadmeSeen();
    }
    if (openRequest === "files") u(true);
    if (openRequest === "about") setAboutOpen(true);
    onRequestHandled();
  }, [openRequest]);
  useEffect(() => {
    if (pingsOpen || readmeOpen || aboutOpen || i) chatRef.current?.onClose();
  }, [pingsOpen, readmeOpen, aboutOpen, i]);
  useEffect(() => {
    if (!chat?.open) return;
    setPingsOpen(false);
    setReadmeOpen(false);
    setAboutOpen(false);
    u(false);
  }, [chat?.open]);
  useEffect(() => {
    onAttention({ unread, readme: !!readme && !readmeSeen, files: hasFiles && !s, hasReadme: !!readme, hasFiles });
  }, [unread, readme, readmeSeen, hasFiles, s]);
  let sidePanelOpen = readmeOpen || pingsOpen || aboutOpen;
  let p = () => {
    l(true);
    try {
      localStorage.setItem(o, "1");
    } catch {}
  };
  let total = a.reduce((h, b) => h + (b.size || 0), 0);
  let zipAll = async () => {
    if (z !== null) return;
    setZErr("");
    setZip(0);
    try {
      let h = new JSZip();
      let b = new Set();
      for (let _ = 0; _ < a.length; _++) {
        let S = a[_];
        let I = await fetch(S.url);
        if (!I.ok) throw new Error(`Couldn't download ${S.name}`);
        let x = await I.blob();
        let g = S.name;
        for (let v = 2; b.has(g); v++) g = S.name.replace(/(\.[^.]*)?$/, ` (${v})$1`);
        b.add(g);
        h.file(g, x, { compression: ALREADY_COMPRESSED.test(g) ? "STORE" : "DEFLATE" });
        setZip(Math.round(((_ + 1) / a.length) * 80));
      }
      let _ = await h.generateAsync({ type: "blob" }, (S) => setZip(80 + Math.round(S.percent * 0.2)));
      downloadBlob(_, `${(t || "Sample files").replace(/[\\/:*?"<>|]+/g, "-").trim()} - sample files.zip`);
      p();
    } catch (h) {
      setZErr(h.message || "Couldn't build the zip. Download the files one by one instead.");
    }
    setZip(null);
  };
  let close = () => {
    u(false);
    p();
  };
  return (
    <>
      {showCoach && phone && <div className="sm:hidden">{coachBubble("top")}</div>}
      {testCases.length > 0 && (
        <Fragment>
          <div
            className={`fixed inset-0 z-30 bg-black/40 sm:hidden transition-opacity duration-300 ${aboutOpen ? "opacity-100" : "opacity-0 pointer-events-none"}`}
            onClick={() => setAboutOpen(false)}
            aria-hidden="true"
          />
          <aside
            ref={aboutPanelRef}
            className={`fixed z-40 bottom-0 right-0 sm:top-0 sm:right-11 w-full sm:w-[28rem] max-sm:h-[88dvh] max-sm:rounded-t-[6px] max-sm:border-t max-sm:border-l-0 flex flex-col bg-gray-900 border-l border-gray-700 shadow-2xl transition-transform duration-300 ease-out ${aboutOpen ? "translate-x-0" : "max-sm:translate-y-[105%] sm:translate-x-[calc(100%+120px)] pointer-events-none"}`}
            role="dialog"
            aria-label="About this session"
            aria-hidden={!aboutOpen}
          >
            <div className="flex items-center gap-2.5 px-5 py-4 border-b border-gray-800">
              <div className="flex-1 min-w-0">
                <div className="text-base font-semibold text-gray-100">About this session</div>
                <div className="text-xs text-gray-500">What this session shows, and anything the sheet didn’t include.</div>
              </div>
              <button onClick={() => setAboutOpen(false)} className="text-gray-500 hover:text-gray-200 p-0.5" title="Close (Esc)">
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="flex-1 overflow-y-auto px-5 py-4 space-y-5">
              <div>
                <div className="text-sm font-semibold text-gray-100">{t}</div>
                <div className="text-xs text-gray-400 mt-0.5">
                  {testCases.length} test{testCases.length === 1 ? "" : "s"}
                  {(() => {
                    let mods = new Set(testCases.map((x) => String(x.module || "").trim()).filter(Boolean)).size;
                    return mods > 1 ? ` · ${mods} modules` : "";
                  })()}
                </div>
              </div>
              <ImportedDataSection testCases={testCases} defaultOpen />
            </div>
          </aside>
        </Fragment>
      )}
      {readme && (
        <Fragment>
          <div
            className={`fixed inset-0 z-30 bg-black/40 sm:hidden transition-opacity duration-300 ${readmeOpen ? "opacity-100" : "opacity-0 pointer-events-none"}`}
            onClick={() => setReadmeOpen(false)}
            aria-hidden="true"
          />
          <aside
            ref={readmePanelRef}
            className={`fixed z-40 bottom-0 right-0 sm:top-0 sm:right-11 w-full sm:w-[28rem] max-sm:h-[88dvh] max-sm:rounded-t-[6px] max-sm:border-t max-sm:border-l-0 flex flex-col bg-gray-900 border-l border-gray-700 shadow-2xl transition-transform duration-300 ease-out ${readmeOpen ? "translate-x-0" : "max-sm:translate-y-[105%] sm:translate-x-[calc(100%+120px)] pointer-events-none"}`}
            role="dialog"
            aria-label="Read me"
            aria-hidden={!readmeOpen}
          >
            <div className="flex items-center gap-2.5 px-5 py-4 border-b border-gray-800">
              <div className="flex-1 min-w-0">
                <div className="text-base font-semibold text-gray-100">Read me</div>
                <div className="text-xs text-gray-500">Instructions for this test round.</div>
              </div>
              <button
                onClick={() => setReadmeOpen(false)}
                className="text-gray-500 hover:text-gray-200 p-0.5"
                title="Close"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="flex-1 overflow-y-auto px-5 py-4">
              <ReadmeContent text={readme} />
            </div>
          </aside>
        </Fragment>
      )}
      {hasFiles && (
      <Fragment>
      <div
        className={`fixed inset-0 z-30 bg-black/40 sm:hidden transition-opacity duration-300 ${i ? "opacity-100" : "opacity-0 pointer-events-none"}`}
        onClick={close}
        aria-hidden="true"
      />
      <aside
        ref={filesPanelRef}
        className={`fixed z-40 bottom-0 right-0 sm:top-0 sm:right-11 w-full sm:w-[28rem] max-sm:h-[88dvh] max-sm:rounded-t-[6px] max-sm:border-t max-sm:border-l-0 flex flex-col bg-gray-900 border-l border-gray-700 shadow-2xl transition-transform duration-300 ease-out ${i ? "translate-x-0" : "max-sm:translate-y-[105%] sm:translate-x-[calc(100%+120px)] pointer-events-none"}`}
        role="dialog"
        aria-label="Sample files"
        aria-hidden={!i}
      >
        <div className="flex items-start gap-2.5 px-5 pt-5 pb-4 border-b border-gray-800">
          <div className="flex-1 min-w-0">
            <div className="text-base font-semibold text-gray-100">
              {s ? "Sample files" : "Download the sample files first"}
            </div>
            <div className="text-xs text-gray-400 mt-1 leading-relaxed">
              {s
                ? "Files you'll need for these tests."
                : `Some tests need ${a.length === 1 ? "this file" : "these files"}. Download ${a.length === 1 ? "it" : "them"} before you start${a.some((h) => /\.zip$/i.test(h.name)) ? ", then unzip" : ""}.`}
            </div>
          </div>
          <button onClick={close} className="text-gray-500 hover:text-gray-200 p-0.5 flex-shrink-0" title="Close">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="flex-1 overflow-y-auto px-5 py-4 space-y-1.5">
          <div className="text-[11px] text-gray-500 mb-2">
            {a.length} file{a.length === 1 ? "" : "s"} · {formatBytes(total)}
          </div>
          {a.map((h) => (
            <a
              href={h.url}
              onClick={p}
              key={h.path}
              className="flex items-center gap-3 p-2 pr-3 bg-gray-800/70 border border-gray-700 rounded-sm text-sm text-gray-200 transition-colors hover:border-amber-600 hover:bg-gray-800"
              title={`Download ${h.name}`}
            >
              <FileThumb file={h} />
              <span className="flex-1 min-w-0">
                <span className="block truncate">{h.name}</span>
                <span className="block text-xs text-gray-500">{formatBytes(h.size)}</span>
              </span>
              <Download className="w-4 h-4 text-amber-400 flex-shrink-0" />
            </a>
          ))}
        </div>
        <div className="px-5 pt-3 pb-5 border-t border-gray-800 space-y-2.5">
          {a.length > 1 && (
            <button
              onClick={zipAll}
              disabled={z !== null}
              className="relative w-full overflow-hidden flex items-center justify-center gap-2 px-4 py-2.5 text-sm font-medium bg-amber-600 text-gray-950 rounded-sm transition-colors hover:bg-amber-500 disabled:cursor-wait"
            >
              {z !== null && (
                <span className="absolute inset-y-0 left-0 bg-amber-400/60 transition-all" style={{ width: `${z}%` }} />
              )}
              <span className="relative flex items-center gap-2">
                <FileDown className="w-4 h-4" />
                {z !== null ? `Zipping… ${z}%` : `Download all as .zip (${formatBytes(total)})`}
              </span>
            </button>
          )}
          {zErr && <div className="text-xs text-red-300">{zErr}</div>}
          {!s && (
            <button onClick={close} className="w-full text-center text-xs text-gray-400 hover:text-gray-200 py-1">
              I already have them
            </button>
          )}
        </div>
      </aside>
      </Fragment>
      )}
      <div
        className={`fixed inset-0 z-30 bg-black/40 sm:hidden transition-opacity duration-300 ${pingsOpen ? "opacity-100" : "opacity-0 pointer-events-none"}`}
        onClick={() => setPingsOpen(false)}
        aria-hidden="true"
      />
      <aside
        ref={pingsPanelRef}
        className={`fixed z-40 bottom-0 right-0 sm:top-0 sm:right-11 w-full sm:w-[28rem] max-sm:h-[88dvh] max-sm:rounded-t-[6px] max-sm:border-t max-sm:border-l-0 flex flex-col bg-gray-900 border-l border-gray-700 shadow-2xl transition-transform duration-300 ease-out ${pingsOpen ? "translate-x-0" : "max-sm:translate-y-[105%] sm:translate-x-[calc(100%+120px)] pointer-events-none"}`}
        role="dialog"
        aria-label="Pings"
        aria-hidden={!pingsOpen}
      >
        <div className="flex items-center gap-2 px-5 py-4 border-b border-gray-800">
          <div className="min-w-0">
            <div className="text-base font-bold text-gray-100">
              Pings {unread > 0 && <span className="text-xs font-normal text-gray-500">{unread} unread</span>}
            </div>
            <div className="text-xs text-gray-500">When someone @mentions you, it shows up here.</div>
          </div>
          {unread > 0 && (
            <button
              onClick={() => markRead(pings.filter((r) => !r.read_at).map((r) => r.id))}
              className="ml-auto text-xs text-gray-400 hover:text-gray-200"
            >
              Mark all as read
            </button>
          )}
          <button onClick={() => setPingsOpen(false)} className={`${unread > 0 ? "" : "ml-auto"} p-1 text-gray-500 hover:text-gray-200`} title="Close" aria-label="Close">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="flex-1 overflow-y-auto">
          {pingState === "setup" ? (
            <div className="p-5 text-sm text-gray-300 space-y-3">
              <div>Pings need a one-time Supabase setup. In Supabase, open the SQL Editor, paste this and click Run:</div>
              <pre className="text-[11px] leading-relaxed bg-gray-950 border border-gray-800 rounded-sm p-3 overflow-x-auto text-gray-300 whitespace-pre">{PING_SETUP_SQL}</pre>
              <button
                onClick={() => navigator.clipboard?.writeText(PING_SETUP_SQL)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs bg-gray-950 border border-gray-800 text-gray-200 rounded-sm hover:bg-gray-700"
              >
                <Copy className="w-3 h-3" /> Copy SQL
              </button>
            </div>
          ) : pingState === "error" ? (
            <div className="p-5 text-sm text-red-300">Couldn't load pings. Try refreshing the page.</div>
          ) : pings.length === 0 ? (
            <div className="p-6 text-center text-sm text-gray-400">
              <AtSign className="w-6 h-6 mx-auto mb-2 text-gray-600" />
              No pings yet. When someone types <span className="text-violet-300 font-semibold">@{n}</span> in a note, it shows up here.
            </div>
          ) : (
            <div className="divide-y divide-gray-800">
              {pings.map((pg) => {
                let tc = testCases.find((r) => r.id === pg.test_case_id);
                return (
                  <button
                    key={pg.id}
                    onClick={() => {
                      markRead([pg.id]);
                      setPingsOpen(false);
                      onOpenPing(pg);
                    }}
                    className={`w-full text-left px-5 py-3 flex gap-3 transition-colors hover:bg-gray-800/60 ${pg.read_at ? "" : "bg-violet-950/20"}`}
                  >
                    <span className={`w-2 h-2 rounded-full mt-1.5 flex-shrink-0 ${pg.read_at ? "bg-transparent" : "bg-red-500"}`} />
                    <Avatar name={pg.from_name} role={pg.from_role === "developer" || pg.from_role === "dev" ? "dev" : pg.from_role === "tester" ? "tester" : null} size={20} />
                    <span className="min-w-0 flex-1">
                      <span className="flex items-baseline gap-2">
                        <span className={`text-sm ${pg.read_at ? "text-gray-300" : "text-gray-100 font-semibold"}`}>
                          {pg.from_name} <span className="font-normal text-gray-400">pinged you</span>
                        </span>
                        <span className="ml-auto text-[11px] text-gray-500 whitespace-nowrap">{timeAgo(pg.created_at)}</span>
                      </span>
                      <span className="block text-xs mt-0.5 truncate">
                        <span className="font-mono text-emerald-400">{tc?.test_id || "Test"}</span>
                        <span className="text-gray-400"> · {tc?.title || "Removed test"}</span>
                      </span>
                      <span className="block text-[11px] text-gray-500 mt-0.5">
                        {pg.field || "Note"}
                        {pg.tester_tab && pg.from_role === "tester" ? "" : pg.tester_tab ? ` · ${pg.tester_tab}'s results` : ""}
                      </span>
                      {pg.snippet && (
                        <span className="block mt-1.5 text-xs text-gray-300 leading-snug border-l-2 border-gray-700 pl-2 line-clamp-3">
                          <MentionText text={pg.snippet} />
                        </span>
                      )}
                    </span>
                  </button>
                );
              })}
            </div>
          )}
        </div>
      </aside>
      {pingToast && (
        <div
          role="status"
          className={`fixed z-40 bottom-28 right-4 max-w-sm px-3 py-2 text-xs rounded-sm border shadow-lg flex items-start gap-2 ${pingToast.ok ? "bg-gray-900 border-emerald-700 text-emerald-200" : "bg-red-950/90 border-red-700 text-red-100"}`}
        >
          {pingToast.ok ? <Check className="w-3.5 h-3.5 mt-px flex-shrink-0" strokeWidth={3} /> : <AlertTriangle className="w-3.5 h-3.5 mt-px flex-shrink-0" />}
          <span className="flex-1">
            {pingToast.ok ? (
              <>Pinged {(pingToast.names || []).join(", ")}</>
            ) : pingToast.setup ? (
              <>
                Couldn't ping {(pingToast.names || []).join(", ")}: Supabase needs a one-time setup.{" "}
                <button
                  className="underline font-medium"
                  onClick={() => {
                    setPingToast(null);
                    u(false);
                    setReadmeOpen(false);
                    setPingsOpen(true);
                  }}
                >
                  Show the SQL
                </button>
              </>
            ) : (
              <>Couldn't ping {(pingToast.names || []).join(", ")}. {pingToast.message}</>
            )}
          </span>
          <button onClick={() => setPingToast(null)} className="opacity-60 hover:opacity-100" aria-label="Dismiss">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}
      <div
        ref={barRef}
        className={`${phone ? "max-sm:hidden " : ""}fixed z-30 sm:z-[45] bottom-14 right-4 flex flex-col items-end gap-2 transition-all duration-300 ease-out sm:top-0 sm:bottom-0 sm:right-0 sm:w-11 sm:items-center sm:justify-end sm:pt-1.5 sm:pb-1.5 sm:gap-1 sm:border-l sm:border-gray-800 sm:bg-gray-900 ${filesOpen || sidePanelOpen ? "max-sm:translate-y-6 max-sm:opacity-0 max-sm:pointer-events-none" : lowered ? "max-sm:translate-y-[46px]" : ""}`}
      >
        <div className="flex flex-col items-center gap-1 sm:mb-auto">
        {onOptions && (
          <button
            onClick={() => {
              u(false);
              setPingsOpen(false);
              setReadmeOpen(false);
              setAboutOpen(false);
              chat?.onClose();
              onOptions();
            }}
            aria-label="Options"
            aria-pressed={optionsActive}
            className={`group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors ${optionsActive ? "bg-gray-700 text-gray-100" : "text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
          >
            <SlidersHorizontal className="w-4 h-4" />
            <RailLabel>Options</RailLabel>
          </button>
        )}
        {chat?.showButton && (
          <button
            onClick={chat.onToggle}
            aria-label={chat.unread ? "Discussion, new messages" : "Discussion"}
            aria-pressed={chat.open}
            className={`group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors ${chat.open ? "bg-gray-700 text-gray-100" : "text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
          >
            <MessageSquare className="w-4 h-4" />
            <RailLabel>Discussion{chat.unread ? " · new messages" : ""}</RailLabel>
            {chat.unread && <span className="absolute top-0.5 right-0.5 w-2 h-2 rounded-full bg-red-500 ring-2 ring-gray-900" />}
          </button>
        )}
        </div>
        <div className="relative flex flex-col items-center gap-1">
        {showCoach && !phone && coachBubble("left")}
        <button
          onClick={() => {
            u(false);
            setReadmeOpen(false);
            setAboutOpen(false);
            setPingsOpen(!pingsOpen);
          }}
          aria-pressed={pingsOpen}
          aria-label={unread ? `Pings, ${unread} unread` : "Pings"}
          className={`group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors ${!pingsOpen && unread > 0 ? "uat-ping-flash" : ""} ${pingsOpen ? "bg-gray-700 text-gray-100" : unread > 0 ? "bg-gray-800 text-gray-100" : "text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
        >
          <style>{`
            @keyframes uat-bell-ring { 0%,100% { transform: rotate(0) } 10% { transform: rotate(16deg) } 20% { transform: rotate(-14deg) } 30% { transform: rotate(11deg) } 40% { transform: rotate(-8deg) } 50% { transform: rotate(5deg) } 60% { transform: rotate(-2deg) } 70% { transform: rotate(0) } }
            @keyframes uat-bell-nudge { 0%,82%,100% { transform: rotate(0) } 85% { transform: rotate(14deg) } 88% { transform: rotate(-12deg) } 91% { transform: rotate(8deg) } 94% { transform: rotate(-5deg) } 97% { transform: rotate(2deg) } }
            .uat-bell-ring { animation: uat-bell-ring 0.9s ease-in-out 2; transform-origin: 50% 10%; }
            @keyframes uat-ping-flash { 0%,100% { background-color: rgb(var(--gray-700)) } 50% { background-color: transparent } }
            .uat-ping-flash { animation: uat-ping-flash 0.8s steps(1, end) infinite; }
            .uat-bell-nudge { animation: uat-bell-nudge 4s ease-in-out infinite; transform-origin: 50% 10%; }
            @media (prefers-reduced-motion: reduce) { .uat-bell-ring, .uat-bell-nudge { animation: none; } .uat-ping-flash { animation: none; background-color: rgb(var(--gray-700)); } }
          `}</style>
          <Bell
            key={ringBurst}
            className={`w-4 h-4 ${!pingsOpen && unread > 0 ? (ringBurst > 0 ? "uat-bell-ring" : "uat-bell-nudge") : ""}`}
            onAnimationEnd={(r) => r.animationName === "uat-bell-ring" && setRingBurst(0)}
          />
          <RailLabel>Pings{unread > 0 ? ` · ${unread} unread` : ""}</RailLabel>
          {unread > 0 && <span className="absolute top-0.5 right-0.5 w-2 h-2 rounded-full bg-red-500 ring-2 ring-gray-900" />}
        </button>
        {readme && (
          <button
            onClick={() => {
              u(false);
              setPingsOpen(false);
              setAboutOpen(false);
              setReadmeOpen(!readmeOpen);
              markReadmeSeen();
            }}
            aria-pressed={readmeOpen}
            className={`group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors ${readmeOpen ? "bg-gray-700 text-gray-100" : !readmeSeen ? "bg-gray-800 text-gray-100" : "text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
            aria-label="Read me"
          >
            <BookOpen className="w-4 h-4" />
            <RailLabel>Read me</RailLabel>
            {!readmeSeen && !readmeOpen && <span className="absolute top-0.5 right-0.5 w-2 h-2 rounded-full bg-red-500 ring-2 ring-gray-900" aria-label="Not read yet" />}
          </button>
        )}
        {hasFiles && (
          <button
            onClick={() => {
              setReadmeOpen(false);
              setPingsOpen(false);
              setAboutOpen(false);
              if (i) close();
              else u(true);
            }}
            aria-pressed={i}
            className={`group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors ${i ? "bg-gray-700 text-gray-100" : !s ? "bg-gray-800 text-gray-100" : "text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
            aria-label="Sample files"
          >
            <Paperclip className="w-4 h-4" />
            <RailLabel>Sample files ({a.length})</RailLabel>
            {!s && !i && <span className="absolute top-0.5 right-0.5 w-2 h-2 rounded-full bg-red-500 ring-2 ring-gray-900" aria-label="Not looked at yet" />}
          </button>
        )}
        </div>
        {overviewUrl !== undefined &&
          (overviewUrl ? (
            <a
              href={overviewUrl}
              target="_blank"
              rel="noopener noreferrer"
              aria-label="Open Test Overview (new tab)"
              className="group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors text-gray-400 hover:bg-gray-800 hover:text-gray-100"
            >
              <Globe className="w-4 h-4" />
              <RailLabel>Test Overview</RailLabel>
            </a>
          ) : (
            <span
              aria-label="Test Overview is turned off"
              tabIndex={0}
              className="group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors text-gray-600 cursor-default"
            >
              <Globe className="w-4 h-4" />
              <RailLabel>Test Overview is off · ask your admin</RailLabel>
            </span>
          ))}
        {testCases.length > 0 && (
          <button
            onClick={() => {
              u(false);
              setPingsOpen(false);
              setReadmeOpen(false);
              setAboutOpen(!aboutOpen);
            }}
            aria-pressed={aboutOpen}
            className={`group relative inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors ${aboutOpen ? "bg-gray-700 text-gray-100" : "text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
            aria-label="About this session"
          >
            <Info className="w-[18px] h-[18px]" />
            <RailLabel>About</RailLabel>
          </button>
        )}
      </div>
    </>
  );
}
// Edit session: the tester "Read me" text.
function ReadmeEditor({ session: e }) {
  let [t, a] = useState(null);
  let [r, o] = useState("");
  let [s, l] = useState("");
  let [i, u] = useState(false);
  let [d, c] = useState(false);
  let [p, h] = useState(false);
  let b = useRef(null);
  useEffect(() => {
    let S = false;
    (async () => {
      let { data: I, error: x } = await supabase.from("sessions").select("readme").eq("id", e.id).single();
      if (S) return;
      if (x) {
        if (isReadmeSetupError(x)) c(true);
        a("");
        o("");
      } else {
        a(I?.readme || "");
        o(I?.readme || "");
      }
    })();
    return () => {
      S = true;
    };
  }, [e.id]);
  let _ = async () => {
    u(true);
    l("");
    let { error: S } = await supabase
      .from("sessions")
      .update({ readme: r.trim() ? r : null })
      .eq("id", e.id);
    u(false);
    if (S) {
      if (isReadmeSetupError(S)) c(true);
      l(S.message || "Couldn't save");
    } else {
      a(r);
      l("Saved");
      setTimeout(() => l((I) => (I === "Saved" ? "" : I)), 2000);
    }
  };
  let S = async (I) => {
    let x = Array.from(I || []);
    if (!x.length) return;
    l("");
    let g = await parseImportFiles(x);
    let v = g.find((k) => k.readmeText);
    if (v) {
      o(v.readmeText);
      l(`Loaded from "${v.name}". Check it, then Save.`);
    } else {
      l('No "Start here" / "Read me" style tab found in that file.');
    }
  };
  return (
    <div>
      <div className="flex items-center justify-between mb-1.5">
        <div className="text-xs font-medium text-gray-400">Read me for testers</div>
        <div className="flex items-center gap-3 text-[11px]">
          <button type="button" onClick={() => b.current?.click()} className="text-gray-400 hover:text-gray-100">
            Load from sheet…
          </button>
          <button type="button" onClick={() => h(!p)} className="text-gray-400 hover:text-gray-100">
            {p ? "Edit" : "Preview"}
          </button>
        </div>
        <input
          ref={b}
          type="file"
          accept=".xlsx,.xlsm,.xls,.ods"
          onChange={(I) => {
            S(I.target.files);
            I.target.value = "";
          }}
          className="hidden"
        />
      </div>
      {d && (
        <div className="mb-2 p-3 bg-amber-950/40 border border-amber-700 rounded-sm text-xs text-amber-100 space-y-2">
          <div className="font-semibold">One-time Supabase setup needed</div>
          <div>In Supabase, open the SQL Editor, paste this line and click Run. Then reopen this window.</div>
          <pre className="bg-gray-950 border border-gray-800 rounded-sm p-2 font-mono text-[11px] text-gray-200 overflow-x-auto">
            {README_SETUP_SQL}
          </pre>
        </div>
      )}
      {t === null ? (
        <div className="text-xs text-gray-500">Loading…</div>
      ) : p ? (
        <div className="max-h-72 overflow-y-auto p-3 bg-gray-950 border border-gray-800 rounded-sm">
          {r.trim() ? <ReadmeContent text={r} /> : <div className="text-xs text-gray-600 italic">Nothing yet.</div>}
        </div>
      ) : (
        <textarea
          value={r}
          onChange={(I) => o(I.target.value)}
          rows={8}
          placeholder={"# Title\n## Section\nA paragraph of instructions.\nTerm :: what it means"}
          className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-600 rounded-sm text-base sm:text-xs font-mono focus:outline-none focus:ring-1 focus:ring-emerald-500 resize-y"
        />
      )}
      <div className="flex items-center justify-between gap-3 mt-1.5">
        <div className="text-[11px] text-gray-500">
          Shown to testers behind a "Read me" button. "# " title, "## " section, "Term :: description".
        </div>
        <div className="flex items-center gap-2 flex-shrink-0">
          {s && <span className={`text-[11px] ${s === "Saved" ? "text-emerald-400" : "text-gray-400"}`}>{s}</span>}
          <button
            type="button"
            onClick={_}
            disabled={i || t === null || r === t}
            className="px-3 py-1.5 text-xs font-medium rounded-sm bg-emerald-600 text-gray-950 hover:bg-emerald-500 disabled:bg-gray-800 disabled:text-gray-500 disabled:cursor-not-allowed"
          >
            {i ? "Saving…" : "Save read me"}
          </button>
        </div>
      </div>
    </div>
  );
}
// "Upload updated sheet" flow, opened from Edit session.
function ResyncTestsModal({ session: e, onClose: t, onDone: a }) {
  let [r, o] = useState(true);
  let [s, l] = useState([]);
  let [i, u] = useState({});
  let [d, c] = useState("");
  let [p, h] = useState(false);
  let [b, _] = useState([]);
  let [S, I] = useState(false);
  let [x, g] = useState(false);
  let [v, k] = useState(null);
  let [C, m] = useState(false);
  let [resyncReadme, setResyncReadme] = useState(true);
  let f = useRef(null);
  useEffect(() => {
    let y = false;
    (async () => {
      let [E, D] = await Promise.all([
        supabase.from("test_cases").select("*").eq("session_id", e.id).order("position"),
        supabase.from("findings").select("*").eq("session_id", e.id),
      ]);
      if (y) return;
      if (E.error || D.error) {
        c((E.error || D.error).message);
      } else {
        l(E.data || []);
        // test case id -> every tester's finding for it
        let O = {};
        (D.data || []).forEach((B) => {
          (O[B.test_case_id] ||= []).push(B);
        });
        u(O);
        if ((E.data || []).length > 0 && !("removed_at" in E.data[0])) h(true);
      }
      o(false);
    })();
    return () => {
      y = true;
    };
  }, [e.id]);
  useEffect(() => {
    let y = (E) => {
      if (E.key === "Escape" && !x) t();
    };
    window.addEventListener("keydown", y);
    return () => window.removeEventListener("keydown", y);
  }, [t, x]);
  let w = async (y) => {
    let E = Array.from(y || []);
    if (E.length === 0) return;
    I(true);
    c("");
    let D = await parseImportFiles(E);
    _(D);
    I(false);
    if (D.every((O) => O.skipped)) {
      c("None of the tabs or files contained a test table.");
    }
  };
  let T = (y) => _(b.map((E) => (E.key === y ? { ...E, include: !E.include } : E)));
  let A = useMemo(() => (b.some((y) => y.include && y.testCases) ? computeResyncPlan(s, b) : null), [s, b]);
  let j = (y) =>
    (i[y.id] || []).some(
      (E) =>
        (E.status && E.status !== "Not Tested") ||
        Object.keys(E.step_checks || {}).length > 0 ||
        Object.keys(E.step_notes || {}).length > 0,
    );
  let M = A
    ? A.entries.filter((y) => y.kind === "match" && y.contentChanged && j(y.existing)).length
    : 0;
  let W = A ? A.removed.filter((y) => j(y)).length : 0;
  let V = async () => {
    let rsOn = resyncReadme && b.some((E) => E.readmeText);
    if (!rsOn && (!A || !A.hasChanges)) return;
    g(true);
    c("");
    try {
      let y = A && A.hasChanges ? await applyResyncPlan(e, A, Object.values(i).flat()) : { flagged: 0 };
      let rs = b.find((E) => E.readmeText);
      if (rs && resyncReadme) {
        let { error: E } = await supabase.from("sessions").update({ readme: rs.readmeText }).eq("id", e.id);
        if (E) {
          throw new Error(
            isReadmeSetupError(E)
              ? `Tests updated, but the Read me needs a one-time setup. In the Supabase SQL Editor run: ${README_SETUP_SQL}`
              : E.message,
          );
        }
        y.readmeUpdated = true;
      }
      k(y);
    } catch (y) {
      c(
        /removed_at|content_updated_at/i.test(y.message || "")
          ? "The database needs a quick update first (see the yellow box above)."
          : y.message || "Update failed",
      );
      if (/removed_at|content_updated_at/i.test(y.message || "")) h(true);
    }
    g(false);
  };
  let F = (y) => y.row?.test_id || y.existing?.test_id || y.test_id || "—";
  let se = (y, E, D, O) =>
    E.length > 0 && (
      <details className="group border border-gray-800 rounded-sm">
        <summary className="flex items-center gap-2 px-3 py-2 cursor-pointer select-none text-sm text-gray-200 hover:bg-gray-800/40">
          <ChevronRight className="w-3.5 h-3.5 text-gray-500 transition-transform group-open:rotate-90" />
          <span className={`font-semibold ${D}`}>{E.length}</span> {y}
        </summary>
        <div className="px-3 pb-2.5 pt-1 space-y-1 max-h-48 overflow-y-auto">
          {E.map((B, Y) => (
            <div className="flex items-baseline gap-2 text-xs" key={Y}>
              <span className="font-mono text-emerald-400 flex-shrink-0">{F(B)}</span>
              <span className="text-gray-400 truncate">{O(B)}</span>
            </div>
          ))}
        </div>
      </details>
    );
  let K = (y) => {
    if (y.skipped) return <span className="text-gray-500">{y.skipped}</span>;
    if (!y.include) return <span className="text-gray-500">Not included · left as is</span>;
    let E = A?.perSource.find((O) => O.name === y.name);
    if (!E) return null;
    if (E.isNewTab) return <span className="text-sky-300">New tab · {E.total} tests</span>;
    let D = [
      E.updated && `${E.updated} updated`,
      E.added && `${E.added} new`,
      E.moved && `${E.moved} moved`,
      E.restored && `${E.restored} restored`,
      E.removed && `${E.removed} removed`,
    ].filter(Boolean);
    return <span className={D.length ? "text-amber-300" : "text-gray-500"}>{D.length ? D.join(" · ") : "No changes"}</span>;
  };
  let G = A ? A.added.length + A.updated.length + A.moved.length + A.restored.length + A.removed.length : 0;
  return (
    <div className="fixed inset-0 z-[60] flex items-center justify-center bg-black/70 p-4 modal-overlay" onClick={() => !x && t()}>
      <div
        className="bg-gray-900 border border-gray-700 rounded-sm w-full max-w-2xl max-h-[calc(100vh-32px)] flex flex-col shadow-2xl"
        onClick={(y) => y.stopPropagation()}
      >
        <div className="flex items-center justify-between px-5 py-3 border-b border-gray-800 flex-shrink-0">
          <div className="min-w-0">
            <h2 className="text-base font-bold text-gray-100">Upload updated sheet</h2>
            <div className="text-xs text-gray-500 truncate">{e.name}</div>
          </div>
          <button onClick={t} disabled={x} className="text-gray-400 hover:text-gray-100 p-1" title="Close">
            <X className="w-5 h-5" />
          </button>
        </div>
        {v ? (
          <div className="flex-1 overflow-y-auto px-5 py-6 text-center">
            <CircleCheck className="w-10 h-10 text-emerald-400 mx-auto mb-3" />
            <div className="text-lg font-semibold text-gray-100 mb-1">Session updated</div>
            <div className="text-sm text-gray-400">
              {!A ? "Read me updated." : null}
              {A && <>{A.updated.length} updated · {A.added.length} new · {A.moved.length} moved
              {A.restored.length ? ` · ${A.restored.length} restored` : ""} · {A.removed.length} removed from sheet</>}
              {A && v.readmeUpdated ? " · Read me updated" : ""}
            </div>
            <div className="text-xs text-gray-500 mt-2">
              All existing results were kept.
              {v.flagged > 0 ? ` ${v.flagged} test${v.flagged === 1 ? " is" : "s are"} flagged "Updated" for testers to re-check.` : ""}
            </div>
          </div>
        ) : (
          <div className="flex-1 overflow-y-auto px-5 py-4 space-y-4">
            {p && (
              <div className="p-3 bg-amber-950/40 border border-amber-700 rounded-sm text-xs text-amber-100 space-y-2">
                <div className="font-semibold">One-time database update needed</div>
                <div>
                  In Supabase, open the SQL Editor, paste these two lines and click Run. Then close and reopen this
                  window.
                </div>
                <pre className="bg-gray-950 border border-gray-800 rounded-sm p-2 font-mono text-[11px] text-gray-200 overflow-x-auto">
                  {`alter table test_cases add column if not exists removed_at timestamptz;
alter table test_cases add column if not exists content_updated_at timestamptz;`}
                </pre>
              </div>
            )}
            {r ? (
              <div className="text-sm text-gray-400">Loading the current tests…</div>
            ) : (
              <>
                <div className="text-xs text-gray-400 leading-relaxed">
                  Tests are matched by tab and test ID. Changed wording is updated, new tests are added, and tests
                  that disappeared from a tab are hidden, never deleted. Status, severity, notes, screenshots and dev
                  notes stay attached. Nothing is saved until you confirm.
                </div>
                <div
                  onClick={() => f.current?.click()}
                  onDragOver={(y) => {
                    y.preventDefault();
                    m(true);
                  }}
                  onDragLeave={() => m(false)}
                  onDrop={(y) => {
                    y.preventDefault();
                    m(false);
                    w(y.dataTransfer.files);
                  }}
                  className={`border-2 border-dashed rounded-sm p-5 text-center cursor-pointer transition-colors ${C ? "border-emerald-500 bg-emerald-950/20" : "border-gray-700 hover:border-gray-600"}`}
                >
                  <Download className="w-5 h-5 text-gray-500 mx-auto mb-1.5" />
                  <div className="text-sm text-gray-300">
                    {S ? "Reading…" : b.length ? "Drop a different file to replace it" : "Drop the updated sheet here or click to choose"}
                  </div>
                  <div className="text-xs text-gray-500 mt-1">.xlsx (all tabs) or one or more CSVs</div>
                  <input
                    ref={f}
                    type="file"
                    multiple
                    accept=".csv,.xlsx,.xlsm,.xls,.ods"
                    onChange={(y) => {
                      w(y.target.files);
                      y.target.value = "";
                    }}
                    className="hidden"
                  />
                </div>
                <SheetLinkImport
                  disabled={S || x}
                  onFile={(y, url) => {
                    saveSessionSheetUrl(e.id, url);
                    w([y]);
                  }}
                />
                {b.length > 0 && (
                  <div className="border border-gray-800 rounded-sm divide-y divide-gray-800 overflow-hidden">
                    {b.map((y) => {
                      let E = !!y.readmeText && y === b.find((O) => O.readmeText);
                      let D = E ? resyncReadme : !!y.include;
                      return (
                        <label
                          key={y.key}
                          className={`flex items-center gap-3 px-3 py-2 text-sm ${y.skipped && !E ? "opacity-50 cursor-not-allowed" : "cursor-pointer hover:bg-gray-800/50"}`}
                        >
                          <input
                            type="checkbox"
                            checked={D}
                            disabled={!!y.skipped && !E}
                            onChange={() => (E ? setResyncReadme(!resyncReadme) : T(y.key))}
                            className="accent-emerald-500 w-4 h-4 flex-shrink-0"
                          />
                          <span className={`flex-1 truncate ${D ? "text-gray-100" : "text-gray-400"}`}>{y.name}</span>
                          <span className="text-xs flex-shrink-0 text-right">
                            {E ? (
                              <span className={D ? "text-sky-300" : "text-gray-500"}>
                                {D ? "Update testers' Read me" : "Read me · left as is"}
                              </span>
                            ) : (
                              K(y)
                            )}
                          </span>
                        </label>
                      );
                    })}
                  </div>
                )}
                {A && (
                  <div className="space-y-2">
                    <div className="text-xs font-medium text-gray-400">
                      What will change
                    </div>
                    {G === 0 && !A.hasChanges && (
                      <div className="text-sm text-gray-400">Everything already matches the sheet. Nothing to update.</div>
                    )}
                    {G === 0 && A.hasChanges && (
                      <div className="text-sm text-gray-400">Only the order of tests changes.</div>
                    )}
                    {se("updated", A.updated, "text-amber-300", (y) =>
                      `${y.changedFields.map((E) => RESYNC_FIELD_LABELS[E] || E).join(", ")} changed`,
                    )}
                    {se("new", A.added, "text-sky-300", (y) => `${y.row.title || ""} · ${y.row.module}`)}
                    {se("moved to another tab", A.moved, "text-violet-300", (y) => `${y.existing.module} → ${y.row.module}`)}
                    {se("restored (back in the sheet)", A.restored, "text-emerald-300", (y) => y.row.title || "")}
                    {se("removed from the sheet (hidden, results kept)", A.removed, "text-red-300", (y) => `${y.title || ""} · ${y.module}`)}
                    {A.leftAlone.length > 0 && (
                      <div className="text-xs text-gray-500">
                        Not in this upload, left as is: {A.leftAlone.join(", ")} ({A.leftAloneCount} test
                        {A.leftAloneCount === 1 ? "" : "s"})
                      </div>
                    )}
                    {M > 0 && (
                      <div className="px-3 py-2 bg-orange-950/30 border border-orange-800/70 rounded-sm text-xs text-orange-200">
                        {M} tested test{M === 1 ? " has" : "s have"} reworded steps or expected results. Ticks on
                        unchanged lines are kept; ticks on reworded lines are cleared, and the test is flagged
                        "Updated" for the tester.
                      </div>
                    )}
                    {W > 0 && (
                      <div className="text-xs text-gray-500">
                        {W} of the removed tests already have results. They're kept and come back if the test returns
                        to the sheet.
                      </div>
                    )}
                  </div>
                )}
              </>
            )}
            {d && (
              <div className="px-3 py-2 bg-red-950/40 border border-red-800 rounded-sm text-xs text-red-200">{d}</div>
            )}
          </div>
        )}
        <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-gray-800 flex-shrink-0">
          {v ? (
            <button
              onClick={a}
              className="px-4 py-1.5 text-sm rounded-sm font-medium bg-emerald-600 text-gray-950 hover:bg-emerald-500"
            >
              Done
            </button>
          ) : (
            <>
              <button onClick={t} disabled={x} className="px-3 py-1.5 text-sm text-gray-400 hover:text-gray-200">
                Cancel
              </button>
              <button
                onClick={V}
                disabled={(!(A && A.hasChanges) && !(resyncReadme && b.some((y) => y.readmeText))) || x || p}
                className="px-4 py-1.5 text-sm rounded-sm font-medium bg-emerald-600 text-gray-950 hover:bg-emerald-500 disabled:bg-gray-700 disabled:text-gray-500 disabled:cursor-not-allowed"
              >
                {x ? "Updating…" : "Update session"}
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
}
// ---- Live findings report (api/report.js on Vercel) ----
// A read-only page with every test and result, as ready-made text, so a developer can hand the link
// to Claude or any AI assistant. Each session has its own secret key; resetting it kills old links.
var reportUrl = (sessionId, key) => `${window.location.origin}/api/report?session=${sessionId}&key=${key}`;
var newReportKey = () => Array.from(crypto.getRandomValues(new Uint8Array(24)), (b) => b.toString(16).padStart(2, "0")).join("");
var REPORT_SETUP_SQL = "alter table sessions add column if not exists report_key text;";
function CopyField({ value, label = "Copy", openable = false }) {
  let [done, setDone] = useState(false);
  return (
    <div className="flex gap-1.5">
      <input readOnly value={value} onFocus={(ev) => ev.target.select()} className="flex-1 min-w-0 h-8 px-2.5 bg-gray-950 border border-gray-800 rounded-sm text-base sm:text-xs font-mono text-gray-300 focus:outline-none focus:border-gray-600" />
      <button
        onClick={async () => {
          try {
            await navigator.clipboard.writeText(value);
          } catch {
            window.prompt("Copy this link:", value);
          }
          setDone(true);
          setTimeout(() => setDone(false), 1600);
        }}
        className={`flex-shrink-0 h-8 px-3 inline-flex items-center gap-1.5 rounded-sm text-xs font-medium ${done ? "border border-green-500/40 bg-green-500/15 text-green-300" : "border border-gray-700 text-gray-200 hover:bg-gray-800"}`}
      >
        {done ? <Check className="w-3.5 h-3.5" strokeWidth={3} /> : <Copy className="w-3.5 h-3.5" />}
        {done ? "Copied" : label}
      </button>
      {openable && (
        <a
          href={value}
          target="_blank"
          rel="noopener noreferrer"
          className="flex-shrink-0 h-8 px-3 inline-flex items-center gap-1.5 rounded-sm text-xs font-medium border border-gray-700 text-gray-200 hover:bg-gray-800"
        >
          <ExternalLink className="w-3.5 h-3.5" />
          Open
        </a>
      )}
    </div>
  );
}
// Developer side panel header: a slowly blinking red "live" dot next to Export when the session has a
// findings report link. Clicking it shows the link to copy or open.
function LiveReportButton({ url }) {
  let [open, setOpen] = useState(false);
  let [pos, setPos] = useState({ top: 0, left: 8, width: 300 });
  let ref = useRef(null);
  let btnRef = useRef(null);
  // Lines up with the side panel: same width, inset 8px on each side.
  useEffect(() => {
    if (!open) return;
    let close = () => setOpen(false);
    window.addEventListener("resize", close);
    return () => window.removeEventListener("resize", close);
  }, [open]);
  let toggle = () => {
    if (!open && btnRef.current) {
      let r = btnRef.current.getBoundingClientRect();
      let side = (btnRef.current.closest("aside") || document.body).getBoundingClientRect();
      setPos({ top: r.bottom + 4, left: side.left + 8, width: Math.max(220, side.width - 16) });
    }
    setOpen(!open);
  };
  useEffect(() => {
    if (!open) return;
    let down = (ev) => ref.current && !ref.current.contains(ev.target) && setOpen(false);
    let key = (ev) => ev.key === "Escape" && setOpen(false);
    document.addEventListener("mousedown", down);
    window.addEventListener("keydown", key);
    return () => {
      document.removeEventListener("mousedown", down);
      window.removeEventListener("keydown", key);
    };
  }, [open]);
  // Off (no link): a still grey dot; the panel explains why the report isn't available.
  return (
    <div className="relative flex-shrink-0" ref={ref}>
      <button
        ref={btnRef}
        onClick={toggle}
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-label={url ? "Live findings report" : "Live findings report (off)"}
        title={open ? undefined : url ? "Live findings report" : "Live findings report: off"}
        className={`w-7 h-7 flex items-center justify-center rounded-sm transition-colors ${open ? "bg-gray-800" : "hover:bg-gray-800"}`}
      >
        {url ? <span className="rec-dot w-2.5 h-2.5 rounded-full bg-red-500" /> : <span className="inline-block w-2.5 h-2.5 rounded-full bg-gray-500" />}
      </button>
      {open && (
        <div className="fixed z-50 p-3.5 bg-gray-900 border border-gray-700 rounded-sm shadow-2xl" style={{ top: pos.top, left: pos.left, width: pos.width }}>
          <div className="flex items-center gap-2 mb-1">
            {url ? <span className="rec-dot w-2 h-2 rounded-full bg-red-500" /> : <span className="inline-block w-2 h-2 rounded-full bg-gray-500 flex-shrink-0" />}
            <span className="text-sm font-semibold text-gray-100">Live findings report{url ? "" : " is off"}</span>
          </div>
          {!url && (
            <div className="text-xs text-gray-400 leading-relaxed">
              Your admin has turned the report link off for this session, or reset it, so any link shared before no longer works.
              Ask your admin to turn it on or send you the new link.
            </div>
          )}
          {url && (
          <Fragment>
          <div className="text-xs text-gray-400 leading-relaxed mb-2.5">
            Always up to date, with every test and result. Paste the link into Claude (or another AI assistant) so it can read the findings.
          </div>
          <CopyField value={url} />
          <div className="flex items-center gap-3 mt-2 text-xs">
            <a href={url} target="_blank" rel="noopener noreferrer" className="text-gray-300 hover:text-gray-100 underline underline-offset-2">
              Open report
            </a>
            <a href={`${url}&format=md`} target="_blank" rel="noopener noreferrer" className="text-gray-400 hover:text-gray-100">
              Plain text
            </a>
            <a href={`${url}&only=issues`} target="_blank" rel="noopener noreferrer" className="text-gray-400 hover:text-gray-100">
              Issues only
            </a>
          </div>
          </Fragment>
          )}
        </div>
      )}
    </div>
  );
}
// Admin → Edit session: make annotated copies for every annotated screenshot in the session at once,
// instead of waiting for each tester to reopen their tests. Originals are never changed.
function AnnotatedCopiesButton({ sessionId }) {
  let [state, setState] = useState({ busy: false, done: 0, total: 0, failed: 0, msg: "" });
  let run = async () => {
    setState({ busy: true, done: 0, total: 0, failed: 0, msg: "" });
    let { data: rows, error } = await supabase.from("findings").select("test_case_id, tester_name, screenshots").eq("session_id", sessionId);
    if (error) return setState({ busy: false, done: 0, total: 0, failed: 0, msg: error.message || "Couldn’t load the results" });
    let stale = (sh) => sh?.path && ((sh.annotations || []).length ? !annotatedCopyFresh(sh) : !!sh.annotated_url);
    let jobs = [];
    (rows || []).forEach((r) => (r.screenshots || []).forEach((sh) => stale(sh) && jobs.push({ r, sh })));
    if (!jobs.length) return setState({ busy: false, done: 0, total: 0, failed: 0, msg: "All annotated screenshots already have an up-to-date copy." });
    let done = 0;
    let failed = 0;
    setState({ busy: true, done, total: jobs.length, failed, msg: "" });
    for (let { r, sh } of jobs) {
      try {
        let patch = (sh.annotations || []).length ? await bakeAnnotatedShot(sh) : { annotated_url: null, annotated_path: null, annotated_for: null };
        // Re-read the tester's latest result so nothing they changed meanwhile is overwritten.
        let { data: cur, error: e2 } = await supabase
          .from("findings")
          .select("screenshots")
          .eq("session_id", sessionId)
          .eq("test_case_id", r.test_case_id)
          .eq("tester_name", r.tester_name)
          .single();
        if (e2) throw e2;
        let list = cur?.screenshots || [];
        let j = list.findIndex((z) => z.path === sh.path);
        if (j < 0 || annotationsKey(list[j].annotations) !== annotationsKey(sh.annotations)) {
          if (patch.annotated_path) supabase.storage.from("screenshots").remove([patch.annotated_path]).catch(() => {});
        } else {
          let next = list.map((z, k) => (k === j ? { ...z, ...patch } : z));
          let { error: e3 } = await supabase
            .from("findings")
            .update({ screenshots: next })
            .eq("session_id", sessionId)
            .eq("test_case_id", r.test_case_id)
            .eq("tester_name", r.tester_name);
          if (e3) throw e3;
          if (sh.annotated_path) supabase.storage.from("screenshots").remove([sh.annotated_path]).catch(() => {});
        }
      } catch (err) {
        console.warn("Annotated copy failed:", err);
        failed++;
      }
      done++;
      setState({ busy: true, done, total: jobs.length, failed, msg: "" });
    }
    setState({
      busy: false,
      done,
      total: jobs.length,
      failed,
      msg: failed
        ? `Updated ${done - failed} of ${jobs.length}. ${failed} couldn’t be made; try again later.`
        : `Updated ${jobs.length} screenshot${jobs.length === 1 ? "" : "s"}.`,
    });
  };
  return (
    <div className="mt-3">
      <button
        disabled={state.busy}
        onClick={run}
        className="h-8 px-3 inline-flex items-center gap-1.5 border border-gray-700 rounded-sm text-xs text-gray-200 hover:bg-gray-800 disabled:opacity-60"
        title="Save a copy with the drawings baked in for every annotated screenshot, so the report shows them"
      >
        <ImageIcon className="w-3.5 h-3.5" />
        {state.busy ? (state.total ? `Updating ${state.done} of ${state.total}…` : "Checking…") : "Update annotated screenshots"}
      </button>
      {state.msg && <div className={`mt-1.5 text-xs ${state.failed ? "text-red-300" : "text-gray-400"}`}>{state.msg}</div>}
      <div className="text-[11px] text-gray-500 mt-1.5 leading-relaxed">
        Makes sure the report shows the arrows, circles and labels testers drew. New annotations are saved automatically; this catches up older ones.
      </div>
    </div>
  );
}
// Admin → Edit session: turn the report link on, copy it, reset it or turn it off. Saves straight away.
function ReportLinkSection({ session }) {
  let [key, setKey] = useState(session.report_key || "");
  let [busy, setBusy] = useState(false);
  let [err, setErr] = useState("");
  let save = async (k) => {
    setBusy(true);
    setErr("");
    let { error } = await supabase.from("session_secrets").upsert({ session_id: session.id, report_key: k });
    setBusy(false);
    if (error) {
      setErr(/report_key/.test(error.message || "") ? `The report link needs a one-time Supabase setup. In the SQL Editor run: ${REPORT_SETUP_SQL}` : error.message || "Couldn’t save");
      return;
    }
    session.report_key = k;
    setKey(k || "");
  };
  return (
    <div>
      {key ? (
        <div className="space-y-2">
          <div className="text-[11px] text-gray-400">For AI assistants (plain text report)</div>
          <CopyField value={reportUrl(session.id, key)} />
          <div className="text-[11px] text-gray-400 pt-1">Test Overview, for anyone in the company (read-only sheet)</div>
          <CopyField value={managerUrl(session.id, key)} />
          <div className="flex items-center gap-3 text-xs">
            <a href={reportUrl(session.id, key)} target="_blank" rel="noopener noreferrer" className="text-gray-300 hover:text-gray-100 underline underline-offset-2">
              Open report
            </a>
            <a href={managerUrl(session.id, key)} target="_blank" rel="noopener noreferrer" className="text-gray-300 hover:text-gray-100 underline underline-offset-2">
              Open Test Overview
            </a>
            <button disabled={busy} onClick={() => save(newReportKey())} className="text-gray-400 hover:text-gray-100" title="Make a new link. The old link stops working straight away.">
              Reset link
            </button>
            <button disabled={busy} onClick={() => save(null)} className="text-red-400 hover:text-red-300">
              Turn off
            </button>
          </div>
        </div>
      ) : (
        <button
          disabled={busy}
          onClick={() => save(newReportKey())}
          className="h-8 px-3 inline-flex items-center gap-1.5 border border-gray-700 rounded-sm text-xs text-gray-200 hover:bg-gray-800 disabled:opacity-50"
        >
          <Link className="w-3.5 h-3.5" /> Turn on report and Test Overview links
        </button>
      )}
      {err && <div className="mt-1.5 text-xs text-red-300 break-words">{err}</div>}
      <div className="text-[11px] text-gray-500 mt-1.5 leading-relaxed">
        Two live, read-only views of every test and result: a plain-text report for AI assistants like Claude, and a sheet-style Test Overview for anyone in the company.
        They share one secret key: anyone with a link can see the results, so share them only with your team. Reset to stop old links working.
      </div>
      {key && <AnnotatedCopiesButton sessionId={session.id} />}
    </div>
  );
}
// Admin → right-hand panel for the selected session, grouped into cards.
// Details and People need the Save bar; the other cards save as you change them.
function SessionEditor({ session: e, onSaved: a, progress = null }) {
  let t = () => {};
  let [resyncOpen, setResyncOpen] = useState(false);
  let [removedTests, setRemovedTests] = useState([]);
  let [activeTests, setActiveTests] = useState(null);
  useEffect(() => {
    let live = true;
    supabase
      .from("test_cases")
      .select("*")
      .eq("session_id", e.id)
      .is("removed_at", null)
      .then(({ data }) => live && setActiveTests(data || []));
    return () => {
      live = false;
    };
  }, [e.id]);
  // Who has logged anything (those names can't be removed; their results stay attached to them).
  let [withResults, setWithResults] = useState(null);
  let [removeTarget, setRemoveTarget] = useState(null); // { field: "testers" | "developers", name }
  let [removeErr, setRemoveErr] = useState("");
  let loadWithResults = async () => {
    let [f, m, dn] = await Promise.all([
      supabase.from("findings").select("tester_name").eq("session_id", e.id),
      supabase.from("done_marks").select("developer_name").eq("session_id", e.id),
      supabase.from("dev_step_notes").select("developer_name").eq("session_id", e.id),
    ]);
    setWithResults({
      testers: new Set((f.data || []).map((x) => x.tester_name)),
      developers: new Set([...(m.data || []), ...(dn.error ? [] : dn.data || [])].map((x) => x.developer_name)),
    });
  };
  useEffect(() => {
    loadWithResults();
  }, [e.id]);
  let canRemove = (field, name) => !!withResults && !withResults[field].has(name);
  // Tester tabs → people. Tests from a tester tab keep their tab in the ID ("T2 1.01"), so each tab can be
  // reassigned on its own even after one person has taken two tabs. Other sessions group by assignee.
  let [assignBusy, setAssignBusy] = useState("");
  let [assignMsg, setAssignMsg] = useState("");
  let tabGroups = (() => {
    let g = {};
    (activeTests || []).forEach((tc) => {
      let m = /^T(\d+)\s/.exec(tc.test_id || "");
      let key = m ? `Tester ${m[1]}` : String(tc.initial_tester || "").trim();
      if (!key) return;
      (g[key] ||= { key, tabNo: m ? m[1] : null, count: 0, who: {} }).count++;
      let w = String(tc.initial_tester || "").trim();
      g[key].who[w] = (g[key].who[w] || 0) + 1;
    });
    return Object.values(g)
      .map((x) => ({ ...x, assignee: Object.entries(x.who).sort((a2, b2) => b2[1] - a2[1])[0]?.[0] || "" }))
      .sort((a2, b2) => a2.key.localeCompare(b2.key, undefined, { numeric: true }));
  })();
  let reassign = async (grp, name) => {
    setAssignBusy(grp.key);
    setAssignMsg("");
    let q = supabase.from("test_cases").update({ initial_tester: name || null }).eq("session_id", e.id);
    q = grp.tabNo ? q.like("test_id", `T${grp.tabNo} %`) : q.eq("initial_tester", grp.assignee);
    let { error } = await q;
    setAssignBusy("");
    if (error) return setAssignMsg(error.message || "Couldn’t reassign.");
    setActiveTests((list) =>
      (list || []).map((tc) =>
        (grp.tabNo ? new RegExp(`^T${grp.tabNo}\\s`).test(tc.test_id || "") : String(tc.initial_tester || "").trim() === grp.assignee)
          ? { ...tc, initial_tester: name || null }
          : tc,
      ),
    );
    setAssignMsg(`${grp.key}’s ${grp.count} test${grp.count === 1 ? "" : "s"} now go${grp.count === 1 ? "es" : ""} to ${name || "nobody (everyone sees them)"}.`);
  };
  let removePerson = async () => {
    let { field, name } = removeTarget;
    setRemoveTarget(null);
    setRemoveErr("");
    // Re-read the latest list first so someone who just joined isn't dropped by mistake.
    let { data, error } = await supabase.from("sessions").select(field).eq("id", e.id).single();
    if (!error) {
      let next = (data?.[field] || []).filter((x) => x !== name);
      ({ error } = await supabase.from("sessions").update({ [field]: next }).eq("id", e.id));
      if (!error) {
        e[field] = next;
        a();
        return;
      }
    }
    setRemoveErr(error.message || "Couldn’t remove that name.");
  };
  let [restoringId, setRestoringId] = useState(null);
  let loadRemovedTests = async () => {
    let { data: E, error: D } = await supabase
      .from("test_cases")
      .select("id, test_id, title, module, removed_at")
      .eq("session_id", e.id)
      .not("removed_at", "is", null)
      .order("position");
    if (!D) setRemovedTests(E || []);
  };
  useEffect(() => {
    loadRemovedTests();
  }, [e.id]);
  let restoreTest = async (E) => {
    setRestoringId(E);
    let { error: D } = await supabase.from("test_cases").update({ removed_at: null }).eq("id", E);
    setRestoringId(null);
    if (!D) setRemovedTests((O) => O.filter((B) => B.id !== E));
  };
  let [r, o] = useState(e.name || "");
  let [shortName, setShortName] = useState(e.short_name || "");
  let shortChanged = shortName.trim() !== String(e.short_name || "").trim();
  let [sheetUrl, setSheetUrl] = useState(e.sheet_url || "");
  let sheetUrlChanged = sheetUrl.trim() !== String(e.sheet_url || "").trim();
  let sheetUrlBad = !!sheetUrl.trim() && !/^https?:\/\//i.test(sheetUrl.trim());
  let [s, l] = useState(e.base_url || "");
  let [i, u] = useState([]);
  let [d, c] = useState([]);
  let [p, h] = useState("");
  let [b, _] = useState("");
  let [S, I] = useState(false);
  let [x, g] = useState("");
  let [testerReq, setTesterReq] = useState(testerCodeOn(e));
  let [devReq, setDevReq] = useState(devCodeOn(e));
  let codesChanged = testerReq !== testerCodeOn(e) || devReq !== devCodeOn(e);
  let v = e.testers || [];
  let k = e.developers || [];
  let C = () => {
    let E = p.trim();
    if (!E) {
      return;
    }
    if (![...v, ...i].some((O) => O.toLowerCase() === E.toLowerCase())) {
      u([...i, E]);
    }
    h("");
  };
  let m = () => {
    let E = b.trim();
    if (!E) {
      return;
    }
    if (![...k, ...d].some((O) => O.toLowerCase() === E.toLowerCase())) {
      c([...d, E]);
    }
    _("");
  };
  let f = (E) => u(i.filter((D, O) => O !== E));
  let w = (E) => c(d.filter((D, O) => O !== E));
  let T = r.trim();
  let A = s.trim();
  let j = (e.base_url || "").trim();
  let M = T && T !== e.name;
  let W = A !== j;
  let V = i.length > 0 || d.length > 0;
  let F = !!T && (M || W || V || codesChanged || shortChanged || sheetUrlChanged) && !sheetUrlBad && !S;
  let se = async () => {
    if (F) {
      I(true);
      g("");
      try {
        let { error: E } = await supabase
          .from("sessions")
          .update({
            name: T,
            testers: [...v, ...i],
            developers: [...k, ...d],
            base_url: A || null,
            ...(codesChanged ? { tester_code_required: testerReq, developer_code_required: devReq } : {}),
            ...(shortChanged ? { short_name: shortName.trim() || null } : {}),
            ...(sheetUrlChanged ? { sheet_url: sheetUrl.trim() || null } : {}),
          })
          .eq("id", e.id);
        if (E && isSheetUrlSetupError(E)) {
          throw new Error(`Saving the Google Sheet link needs a one-time Supabase setup. In the SQL Editor run: ${SHEET_URL_SETUP_SQL}`);
        }
        if (E && isShortNameSetupError(E)) {
          throw new Error(`Saving a short name needs a one-time Supabase setup. In the SQL Editor run: ${SHORT_NAME_SETUP_SQL}`);
        }
        if (E && isCodeToggleSetupError(E)) {
          throw new Error(`Turning codes on or off needs a one-time Supabase setup. In the SQL Editor run: ${CODE_TOGGLE_SETUP_SQL}`);
        }
        if (E) {
          throw E;
        }
        // Stay on this session: clear the "added" lists and saving state; the list reloads with the saved values.
        u([]);
        c([]);
        I(false);
        a();
      } catch (E) {
        g(E.message || "Save failed");
        I(false);
      }
    }
  };
  let discard = () => {
    o(e.name || "");
    setShortName(e.short_name || "");
    setSheetUrl(e.sheet_url || "");
    l(e.base_url || "");
    u([]);
    c([]);
    h("");
    _("");
    g("");
    setTesterReq(testerCodeOn(e));
    setDevReq(devCodeOn(e));
  };
  let dirty = M || W || V || codesChanged || shortChanged || sheetUrlChanged;
  return (
    <div className="flex flex-col gap-4">
      <div>
        <h2 className="text-lg font-semibold text-gray-100 break-words">{e.name}</h2>
        <div className="text-xs text-gray-500 mt-0.5 flex flex-wrap gap-x-1.5">
          <span>Created {e.created_at ? new Date(e.created_at).toLocaleDateString() : ""}</span>
          {progress && progress.loaded && progress.total > 0 && (
            <Fragment>
              <span className="text-gray-700">·</span>
              <span>
                <span className="text-gray-300">{progress.tested}</span>/{progress.total} tested
              </span>
              {progress.failed > 0 && (
                <Fragment>
                  <span className="text-gray-700">·</span>
                  <span className="text-red-400">{progress.failed} failed</span>
                </Fragment>
              )}
            </Fragment>
          )}
        </div>
      </div>
      <AdminCard title="Invite people" desc="Share one link. People pick their role when they open it, and enter the code if it’s on." unsaved={V || codesChanged}>
        <div>
          <div className="text-xs font-medium text-gray-400 mb-1.5">Session link</div>
          <CopyField value={sessionUrl(e.id)} openable />
        </div>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          <div className="border border-gray-800 rounded-sm p-3.5 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <div className="text-sm font-semibold text-gray-100">
                Testers <span className="font-normal text-gray-500">({v.length + i.length})</span>
              </div>
              <CodeSwitch on={testerReq} onChange={setTesterReq} label="Testers need a code" />
            </div>
            <div>
              <div className="text-[11px] text-gray-500 mb-1">{testerReq ? "Access code" : "Code off: they just pick their name"}</div>
              {testerReq && <CopyField value={String(e.tester_code || "")} label="Copy" />}
            </div>
            <div>
              <div className="text-[11px] text-gray-500 mb-1.5">People</div>
                {v.length > 0 && (
                  <div className="flex flex-wrap gap-1.5 mb-2">
                    {v.map((E) => (
                      <span
                        className="inline-flex items-center gap-1.5 px-2 py-0.5 bg-gray-950 border border-gray-800 text-gray-300 rounded-sm text-xs"
                        key={E}
                      >
                        {E}
                        {canRemove("testers", E) && (
                          <button
                            onClick={() => setRemoveTarget({ field: "testers", name: E })}
                            className="-mr-1 p-0.5 text-gray-500 hover:text-red-300"
                            aria-label={`Remove ${E}`}
                            title="No results yet, so this name can be removed"
                          >
                            <X className="w-3 h-3" />
                          </button>
                        )}
                      </span>
                    ))}
                  </div>
                )}
                {i.length > 0 && (
                  <div className="flex flex-wrap gap-1.5 mb-2">
                    {i.map((E, D) => (
                      <span
                        className="inline-flex items-center gap-1 px-2 py-0.5 bg-emerald-900/40 border border-emerald-700 text-emerald-200 rounded-sm text-xs"
                        key={D}
                      >
                        {E}
                        <button
                          onClick={() => f(D)}
                          className="text-emerald-300 hover:text-emerald-100"
                          title="Remove from this edit"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </span>
                    ))}
                  </div>
                )}
                <div className="flex gap-2">
                  <input
                    type="text"
                    value={p}
                    onChange={(E) => h(E.target.value)}
                    onKeyDown={(E) => {
                      if (E.key === "Enter") {
                        E.preventDefault();
                        C();
                      }
                    }}
                    placeholder="Add a tester name"
                    className="flex-1 px-3 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-sm focus:outline-none focus:border-emerald-500"
                  />
                  <button
                    onClick={C}
                    disabled={!p.trim()}
                    className="px-3 py-1.5 text-xs font-medium bg-emerald-600 text-gray-950 rounded-sm hover:bg-emerald-500 disabled:bg-gray-800 disabled:text-gray-500"
                  >
                    Add
                  </button>
                </div>
            </div>
            <div>
              <div className="text-[11px] text-gray-500 mb-1">Direct link (skips the role picker)</div>
              <CopyField value={portalUrl("tester", e.id)} label="Copy" />
            </div>
          </div>
          <div className="border border-gray-800 rounded-sm p-3.5 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <div className="text-sm font-semibold text-gray-100">
                Developers <span className="font-normal text-gray-500">({k.length + d.length})</span>
              </div>
              <CodeSwitch on={devReq} onChange={setDevReq} label="Developers need a code" />
            </div>
            <div>
              <div className="text-[11px] text-gray-500 mb-1">{devReq ? "Access code" : "Code off: they just pick their name"}</div>
              {devReq && <CopyField value={String(e.developer_code || "")} label="Copy" />}
            </div>
            <div>
              <div className="text-[11px] text-gray-500 mb-1.5">People</div>
                {k.length > 0 && (
                  <div className="flex flex-wrap gap-1.5 mb-2">
                    {k.map((E) => (
                      <span
                        className="inline-flex items-center gap-1.5 px-2 py-0.5 bg-gray-950 border border-gray-800 text-gray-300 rounded-sm text-xs"
                        key={E}
                      >
                        {E}
                        {canRemove("developers", E) && (
                          <button
                            onClick={() => setRemoveTarget({ field: "developers", name: E })}
                            className="-mr-1 p-0.5 text-gray-500 hover:text-red-300"
                            aria-label={`Remove ${E}`}
                            title="No results yet, so this name can be removed"
                          >
                            <X className="w-3 h-3" />
                          </button>
                        )}
                      </span>
                    ))}
                  </div>
                )}
                {d.length > 0 && (
                  <div className="flex flex-wrap gap-1.5 mb-2">
                    {d.map((E, D) => (
                      <span
                        className="inline-flex items-center gap-1 px-2 py-0.5 bg-emerald-900/40 border border-emerald-700 text-emerald-200 rounded-sm text-xs"
                        key={D}
                      >
                        {E}
                        <button
                          onClick={() => w(D)}
                          className="text-emerald-300 hover:text-emerald-100"
                          title="Remove from this edit"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </span>
                    ))}
                  </div>
                )}
                <div className="flex gap-2">
                  <input
                    type="text"
                    value={b}
                    onChange={(E) => _(E.target.value)}
                    onKeyDown={(E) => {
                      if (E.key === "Enter") {
                        E.preventDefault();
                        m();
                      }
                    }}
                    placeholder="Add a developer name"
                    className="flex-1 px-3 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-sm focus:outline-none focus:border-emerald-500"
                  />
                  <button
                    onClick={m}
                    disabled={!b.trim()}
                    className="px-3 py-1.5 text-xs font-medium bg-emerald-600 text-gray-950 rounded-sm hover:bg-emerald-500 disabled:bg-gray-800 disabled:text-gray-500"
                  >
                    Add
                  </button>
                </div>
            </div>
            <div>
              <div className="text-[11px] text-gray-500 mb-1">Direct link (skips the role picker)</div>
              <CopyField value={portalUrl("dev", e.id)} label="Copy" />
            </div>
          </div>
        </div>
        <div className="text-[11px] text-gray-500 leading-relaxed">
          Names with no results yet can be removed with ×; anyone who has logged results stays, so their work isn’t lost. If you switch a code back on, anyone who signed in while it was off is asked for it on their next visit.
        </div>
        {tabGroups.length > 0 && (
          <div className="border-t border-gray-800 pt-4">
            <div className="text-xs font-medium text-gray-400 mb-0.5">Tester tabs</div>
            <div className="text-[11px] text-gray-500 mb-2 leading-relaxed">
              Who runs each set of tests. Their set becomes their Suggested list, and their progress counts just those tests. Saves straight away.
            </div>
            <div className="border border-gray-800 rounded-sm divide-y divide-gray-800">
              {tabGroups.map((g) => {
                let opts = Array.from(new Set([...(e.testers || []), g.assignee].filter(Boolean)));
                return (
                  <div key={g.key} className="flex items-center gap-3 px-3 py-2 text-sm">
                    <div className="flex-1 min-w-0">
                      <div className="text-gray-100">{g.key}</div>
                      <div className="text-[11px] text-gray-500">{g.count} test{g.count === 1 ? "" : "s"}</div>
                    </div>
                    <select
                      value={g.assignee}
                      disabled={assignBusy === g.key}
                      onChange={(ev) => reassign(g, ev.target.value)}
                      aria-label={`Who runs ${g.key}`}
                      className="h-8 max-w-[55%] px-2 bg-gray-950 border border-gray-800 rounded-sm text-base sm:text-sm text-gray-100 focus:outline-none focus:border-gray-600"
                    >
                      {opts.map((n) => (
                        <option key={n} value={n}>
                          {n}
                        </option>
                      ))}
                      <option value="">Nobody (everyone sees them)</option>
                    </select>
                  </div>
                );
              })}
            </div>
            {assignMsg && <div className="mt-1.5 text-xs text-gray-400">{assignMsg}</div>}
          </div>
        )}
      </AdminCard>
      <AdminCard title="Reports" desc="Live, read-only views of every result. Changes here save straight away.">
        <ReportLinkSection session={e} />
      </AdminCard>
      <AdminCard title="Test cases" unsaved={sheetUrlChanged}>
              <div>
                <label className="block text-xs font-medium text-gray-400 mb-1.5">
                  Google Sheet link <span className="normal-case font-normal text-gray-500">(optional)</span>
                </label>
                <input
                  type="url"
                  value={sheetUrl}
                  onChange={(E) => setSheetUrl(E.target.value)}
                  placeholder="https://docs.google.com/spreadsheets/d/…"
                  className={`w-full px-3 py-2 bg-gray-950 border text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-sm focus:outline-none focus:border-emerald-500 ${sheetUrlBad ? "border-red-600" : "border-gray-800"}`}
                />
                <div className={`text-[11px] mt-1 ${sheetUrlBad ? "text-red-400" : "text-gray-500"}`}>
                  {sheetUrlBad
                    ? "Paste the full link, starting with https://"
                    : "Testers and developers get an “Open Google Sheet” link in the Focus tests window. Filled in automatically when you import from a link."}
                </div>
              </div>
        <div>
          <div className="text-xs font-medium text-gray-400 mb-1.5">Update tests</div>
                <button
                  onClick={() => setResyncOpen(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-gray-200 bg-gray-800 hover:bg-gray-700 border border-gray-700 rounded-sm transition-colors"
                >
                  <RefreshCw className="w-3.5 h-3.5" /> Upload updated sheet
                </button>
                <div className="text-[11px] text-gray-500 mt-1.5 leading-relaxed">
                  Updates wording, adds new tests and tabs, and hides tests removed from the sheet. Existing results are
                  kept. You'll see a summary before anything changes.
                </div>
                {removedTests.length > 0 && (
                  <details className="group mt-2 border border-gray-800 rounded-sm">
                    <summary className="flex items-center gap-2 px-3 py-2 cursor-pointer select-none text-xs text-gray-300 hover:bg-gray-800/40">
                      <ChevronRight className="w-3.5 h-3.5 text-gray-500 transition-transform group-open:rotate-90" />
                      Removed from sheet ({removedTests.length}) · hidden from testers, results kept
                    </summary>
                    <div className="px-3 pb-2 pt-1 space-y-1 max-h-48 overflow-y-auto">
                      {removedTests.map((E) => (
                        <div className="flex items-center gap-2 text-xs" key={E.id}>
                          <span className="font-mono text-emerald-400 flex-shrink-0">{E.test_id || "—"}</span>
                          <span className="text-gray-400 truncate flex-1">
                            {E.title} · {E.module}
                          </span>
                          <button
                            onClick={() => restoreTest(E.id)}
                            disabled={restoringId === E.id}
                            className="flex-shrink-0 px-2 py-0.5 text-[11px] text-gray-300 border border-gray-700 rounded-sm hover:bg-gray-800 disabled:text-gray-600"
                          >
                            {restoringId === E.id ? "Restoring…" : "Restore"}
                          </button>
                        </div>
                      ))}
                    </div>
                  </details>
                )}
        </div>
        {activeTests && activeTests.length > 0 && (
          <ImportedDataSection
            testCases={activeTests}
            fixHint="To add something that’s missing, add the column to the sheet and use Upload updated sheet."
          />
        )}
      </AdminCard>
      <AdminCard title="Tester guide" desc="What testers see when they open the session. Changes here save straight away.">
        <ReadmeEditor session={e} />
        <SampleFilesManager session={e} />
      </AdminCard>
      <AdminCard title="Settings" unsaved={M || shortChanged || W}>
              <div>
                <label className="block text-xs font-medium text-gray-400 mb-1.5">
                  Session name
                </label>
                <input
                  type="text"
                  value={r}
                  onChange={(E) => o(E.target.value)}
                  className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 rounded-sm text-base sm:text-sm focus:outline-none focus:border-emerald-500"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-gray-400 mb-1.5">
                  Short name <span className="normal-case font-normal text-gray-500">(optional, for the browser tab)</span>
                </label>
                <input
                  type="text"
                  value={shortName}
                  maxLength={24}
                  onChange={(E) => setShortName(E.target.value)}
                  placeholder={sessionShortName({ name: r })}
                  className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-sm focus:outline-none focus:border-emerald-500"
                />
                <div className="text-[11px] text-gray-500 mt-1">
                  Tabs will read “{shortName.trim() || sessionShortName({ name: r })} · Tester – {APP_NAME}”. Leave empty to use the first word of the session name.
                </div>
              </div>
              <div>
                <label className="block text-xs font-medium text-gray-400 mb-1.5">
                  Path chip prefix <span className="normal-case font-normal text-gray-500">(optional)</span>
                </label>
                <input
                  type="text"
                  value={s}
                  onChange={(E) => l(E.target.value)}
                  placeholder="https://localhost:3000"
                  autoCapitalize="off"
                  autoComplete="off"
                  spellCheck="false"
                  className={`w-full px-3 py-2 text-sm font-mono bg-gray-950 border text-gray-100 placeholder-gray-500 rounded-sm focus:outline-none focus:border-emerald-500 ${s.trim() ? "border-emerald-800" : "border-gray-800"}`}
                />
                <div className="text-[11px] text-gray-500 mt-1.5 leading-relaxed">
                  Default for both portals. Testers and developers can still override this in their own Options,
                  their overrides take precedence.
                </div>
              </div>
        <PreviewSetting session={e} />
      </AdminCard>
          {x && (
            <div className="px-3 py-2 bg-red-950/40 border border-red-800 rounded-sm text-xs text-red-200">
              {x}
            </div>
          )}
      {removeErr && <div className="text-xs text-red-300">{removeErr}</div>}
      {removeTarget && (
        <ConfirmDialog
          title={`Remove ${removeTarget.name}?`}
          message={`${removeTarget.name} will be taken off this session’s ${removeTarget.field === "testers" ? "tester" : "developer"} list. They haven’t logged anything yet, so nothing is lost, and they can add their name again from the sign-in page if needed.`}
          confirmLabel="Remove"
          danger={true}
          onConfirm={removePerson}
          onCancel={() => setRemoveTarget(null)}
        />
      )}
      {(dirty || S || x) && (
        <div className="sticky bottom-4 z-10 -mx-1 mb-4 rounded-sm bg-gray-900 shadow-2xl">
        <div className="px-4 py-3 flex items-center gap-3 rounded-sm bg-yellow-500/15 border border-yellow-500/60">
          <span className="w-2 h-2 rounded-full bg-yellow-400 flex-shrink-0" aria-hidden="true" />
          <span className="flex-1 text-sm font-medium text-gray-100">{sheetUrlBad ? "Fix the Google Sheet link to save." : "You have unsaved changes. Cards with changes are marked Unsaved."}</span>
          <button onClick={discard} disabled={S} className="px-3 py-1.5 text-sm text-gray-300 hover:text-gray-100">
            Discard
          </button>
          <button
            onClick={se}
            disabled={!F}
            className="px-4 py-1.5 text-sm rounded-sm font-medium bg-emerald-600 text-gray-950 hover:bg-emerald-500 disabled:bg-gray-700 disabled:text-gray-500 disabled:cursor-not-allowed"
          >
            {S ? "Saving…" : "Save"}
          </button>
        </div>
        </div>
      )}
      {resyncOpen && (
        <div>
          <ResyncTestsModal
            session={e}
            onClose={() => setResyncOpen(false)}
            onDone={() => {
              setResyncOpen(false);
              a();
            }}
          />
        </div>
      )}
    </div>
  );
}
// Admin → Settings: turn the mobile preview panel on or off for this session. Saves straight away.
var PREVIEW_SETUP_SQL = "alter table sessions add column if not exists preview_enabled boolean default false;";
function PreviewSetting({ session }) {
  let [on, setOn] = useState(session.preview_enabled === true);
  let [busy, setBusy] = useState(false);
  let [err, setErr] = useState("");
  let save = async (v) => {
    setBusy(true);
    setErr("");
    let { error } = await supabase.from("sessions").update({ preview_enabled: v }).eq("id", session.id);
    setBusy(false);
    if (error) {
      setErr(/preview_enabled/.test(error.message || "") ? `This needs a one-time Supabase setup. In the SQL Editor run: ${PREVIEW_SETUP_SQL}` : error.message || "Couldn’t save");
      return;
    }
    session.preview_enabled = v;
    setOn(v);
  };
  return (
    <div>
      <div className="flex items-center gap-3">
        <div className="flex-1 min-w-0">
          <div className="text-sm text-gray-100">Mobile preview panel</div>
          <div className="text-[11px] text-gray-500 leading-relaxed">
            Clicking a path chip also shows that page at phone size beside the test, on desktop. The page still opens in a new tab. Saves straight away.
          </div>
        </div>
        <CodeSwitch on={on} onChange={(v) => !busy && save(v)} label="Mobile preview panel" />
      </div>
      {err && <div className="mt-1.5 text-xs text-red-300 break-words">{err}</div>}
      <details className="group mt-2 border border-gray-800 rounded-sm">
        <summary className="flex items-center gap-2 px-3 py-2 cursor-pointer select-none text-xs text-gray-300 hover:bg-gray-800/40">
          <ChevronRight className="w-3.5 h-3.5 text-gray-500 transition-transform group-open:rotate-90" />
          Pages that need a login? What the site’s developers need to change
        </summary>
        <div className="px-3 pb-3 pt-1 space-y-2 text-xs text-gray-400 leading-relaxed">
          <p>
            Browsers block a site’s login when that site is shown inside another one, so testers can get stuck at the sign-in page in the panel. The site under test can allow it:
          </p>
          <p>
            <span className="text-gray-200 font-medium">The change (test site only):</span> set its login (session) cookie to{" "}
            <code className="px-1 py-px rounded-sm bg-gray-950 border border-gray-800 font-mono text-[11px] text-gray-200">SameSite=None; Secure; Partitioned</code>.
          </p>
          <p>
            <span className="text-gray-200 font-medium">What it does:</span> lets the login work inside the panel. <span className="font-mono">Partitioned</span> keeps that login separate for each site that embeds it, so it doesn’t affect the normal site.
          </p>
          <p>
            <span className="text-gray-200 font-medium">Limits:</span> testers sign in once inside the panel, separately from their usual tab. Safari may still block it, so use Chrome.
          </p>
        </div>
      </details>
    </div>
  );
}
function AdminCard({ title, desc, children, unsaved = false, action = null }) {
  return (
    <section className={`bg-gray-900 border rounded-sm ${unsaved ? "border-gray-600" : "border-gray-800"}`}>
      <div className="px-5 pt-4 pb-3 border-b border-gray-800 flex items-start gap-3">
        <div className="flex-1 min-w-0">
          <h3 className="text-sm font-semibold text-gray-100 flex items-center gap-2">
            {title}
            {unsaved && <span className="px-1.5 py-0.5 rounded-sm bg-yellow-500/15 text-yellow-300 text-[11px] font-medium">Unsaved</span>}
          </h3>
          {desc && <p className="text-xs text-gray-500 mt-0.5 leading-relaxed">{desc}</p>}
        </div>
        {action}
      </div>
      <div className="px-5 py-4 space-y-5">{children}</div>
    </section>
  );
}
function CreateSessionWizard({ onCancel: e, onCreated: t }) {
  let [wizSheetUrl, setWizSheetUrl] = useState("");
  let [a, r] = useState("");
  let [o, s] = useState(null);
  let [l, i] = useState(null);
  let [u, d] = useState("");
  let [c, p] = useState([]);
  let [h, b] = useState([]);
  let [_, S] = useState("");
  let [I, x] = useState("");
  let [g, v] = useState(randomCode());
  let [k, C] = useState(randomCode());
  let [testerCodeReq, setTesterCodeReq] = useState(true);
  let [devCodeReq, setDevCodeReq] = useState(true);
  let [m, f] = useState("");
  let [w, T] = useState(false);
  let [A, j] = useState("");
  let [M, W] = useState(false);
  let [Q, setImportSources] = useState([]);
  let [sampleFiles, setSampleFiles] = useState([]);
  let [useReadme, setUseReadme] = useState(true);
  let V = useRef(null);
  let F = async () => {
    let P = false;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(PRO_CSV_PROMPT);
        P = true;
      }
    } catch (X) {
      console.warn("Clipboard API failed, falling back:", X);
    }
    if (!P) {
      try {
        let X = document.createElement("textarea");
        X.value = PRO_CSV_PROMPT;
        X.style.position = "fixed";
        X.style.opacity = "0";
        document.body.appendChild(X);
        X.focus();
        X.select();
        P = document.execCommand("copy");
        document.body.removeChild(X);
      } catch (X) {
        console.error("Fallback copy failed:", X);
      }
    }
    if (P) {
      W(true);
      setTimeout(() => W(false), 2000);
    }
  };
  let [se, E] = useState([]);
  let [D, O] = useState([]);
  let [B, ne] = useState(() => {
    try {
      return JSON.parse(localStorage.getItem("uat-pro-hidden-testers") || "[]");
    } catch {
      return [];
    }
  });
  let [he, ie] = useState(() => {
    try {
      return JSON.parse(localStorage.getItem("uat-pro-hidden-devs") || "[]");
    } catch {
      return [];
    }
  });
  useEffect(() => {
    let P = false;
    (async () => {
      let { data: X, error: ve } = await supabase
        .from("sessions")
        .select("testers, developers")
        .order("created_at", {
          ascending: false,
        })
        .limit(50);
      if (P || ve || !X) {
        return;
      }
      let de = new Set();
      let N = new Set();
      for (let G of X) {
        (G.testers || []).forEach((Q) => Q && de.add(Q));
        (G.developers || []).forEach((Q) => Q && N.add(Q));
      }
      E([...de].sort((G, Q) => G.localeCompare(Q)));
      O([...N].sort((G, Q) => G.localeCompare(Q)));
    })();
    return () => {
      P = true;
    };
  }, []);
  let ue = (P, X) => {
    try {
      localStorage.setItem(P, JSON.stringify(X));
    } catch {}
  };
  let pe = (P) => {
    let X = Array.from(new Set([...B, P]));
    ne(X);
    ue("uat-pro-hidden-testers", X);
  };
  let me = (P) => {
    let X = Array.from(new Set([...he, P]));
    ie(X);
    ue("uat-pro-hidden-devs", X);
  };
  let Y = () => {
    ne([]);
    ue("uat-pro-hidden-testers", []);
  };
  let fe = () => {
    ie([]);
    ue("uat-pro-hidden-devs", []);
  };
  let Ce = se.filter((P) => !B.includes(P) && !c.includes(P));
  let be = D.filter((P) => !he.includes(P) && !h.includes(P));
  useEffect(() => {
    if (l) {
      if (!a && o) {
        let P = o.name
          .replace(/\.[a-z0-9]+$/i, "")
          .replace(/[_-]/g, " ")
          .trim();
        r(P);
      }
      p((P) => Array.from(new Set([...P, ...(l.testers || [])])));
    }
  }, [l]);
  // Accepts one or more CSV files and/or spreadsheets (.xlsx). Each CSV file and each
  // spreadsheet tab becomes a "source" the admin can tick on or off.
  let xe = async (P) => {
    let X = Array.from(P || []);
    if (X.length === 0) {
      return;
    }
    s({
      name: X.length === 1 ? X[0].name : `${X.length} files`,
    });
    d("");
    i(null);
    setImportSources([]);
    let ve = await parseImportFiles(X);
    if (X.length === 1) {
      s(X[0]);
    } else {
      s({
        name: X[0].name,
        label: `${X.length} files`,
      });
    }
    setImportSources(ve);
    let de = combineImportSources(ve);
    if (de) {
      i(de);
    } else if (ve.length === 1 && ve[0].skipped) {
      d(ve[0].skipped);
    } else if (ve.every((N) => N.skipped)) {
      d("None of the tabs or files contained a test table. Each needs a header row with at least an ID column and a Title/Test or Steps column.");
    } else {
      d("Tick at least one tab below to import.");
    }
  };
  let toggleImportSource = (P) => {
    let X = Q.map((de) => (de.key === P ? { ...de, include: !de.include } : de));
    setImportSources(X);
    let ve = combineImportSources(X);
    i(ve);
    d(ve ? "" : "Tick at least one tab below to import.");
  };
  let $ = () => {
    let P = _.trim();
    if (P && !c.includes(P)) {
      p([...c, P]);
    }
    S("");
  };
  let H = () => {
    let P = I.trim();
    if (P && !h.includes(P)) {
      b([...h, P]);
    }
    x("");
  };
  let K = a.trim() && l && (!testerCodeReq || g.length === 4) && (!devCodeReq || k.length === 4) && !w;
  let te = async () => {
    T(true);
    j("");
    try {
      // Upload sample files first (under a pre-made session id) so a failed upload never leaves a half-made session.
      let sid = crypto.randomUUID ? crypto.randomUUID() : undefined;
      let uploadedSamples = [];
      if (sampleFiles.length > 0) {
        if (!sid) {
          throw new Error("This browser can't attach files here. Create the session, then add files from Edit.");
        }
        uploadedSamples = await uploadSampleFiles(sid, sampleFiles);
      }
      let { data: P, error: X } = await supabase
        .from("sessions")
        .insert({
          ...(sid ? { id: sid } : {}),
          name: a.trim(),
          testers: c,
          developers: h,
          tester_col_header: l.testerColHeader || "Tester",
          base_url: m.trim() || null,
          ...(testerCodeReq ? {} : { tester_code_required: false }),
          ...(devCodeReq ? {} : { developer_code_required: false }),
          ...(uploadedSamples.length ? { sample_files: uploadedSamples } : {}),
          ...(useReadme && Q.find((N) => N.readmeText) ? { readme: Q.find((N) => N.readmeText).readmeText } : {}),
        })
        .select()
        .single();
      if (X && isCodeToggleSetupError(X)) {
        throw new Error(
          `Turning codes off needs a one-time Supabase setup. In the SQL Editor run: ${CODE_TOGGLE_SETUP_SQL}  (or switch the codes back on and create the session).`,
        );
      }
      if (X && isReadmeSetupError(X)) {
        throw new Error(
          `The Read me needs a one-time Supabase setup. In the SQL Editor run: ${README_SETUP_SQL}  (or untick "Use as Read me" and create the session without it).`,
        );
      }
      if (X) {
        if (uploadedSamples.length) {
          await supabase.storage.from(SAMPLE_BUCKET).remove(uploadedSamples.map((N) => N.path));
          if (isSampleSetupError(X)) throw new Error(SAMPLE_SETUP_MESSAGE);
        }
        throw X;
      }
      // Codes live in session_secrets (admins only), not on the session itself.
      {
        let { error: secErr } = await supabase.from("session_secrets").upsert({ session_id: P.id, tester_code: g, developer_code: k });
        if (secErr) {
          await supabase.from("sessions").delete().eq("id", P.id);
          throw secErr;
        }
        P = { ...P, tester_code: g, developer_code: k, report_key: null };
      }
      if (wizSheetUrl) await saveSessionSheetUrl(P.id, wizSheetUrl);
      let ve = l.testCases.map((N) => ({
        session_id: P.id,
        position: N.position,
        row_num: N.rowNum,
        test_id: N.testId,
        module: N.module,
        feature: N.feature,
        title: N.title,
        pre_conditions: N.preConditions,
        test_data: N.testData,
        steps: N.steps,
        expected_result: N.expectedResult,
        downstream_check: N.downstreamCheck,
        edge_case: N.edgeCase,
        dev_branch_name: N.devBranchName,
        initial_tester: N.initialTester,
        focus: N.focus || null,
        priority: N.priority || null,
      }));
      let { error: de } = await supabase.from("test_cases").insert(ve);
      if (de && /focus|priority/i.test(de.message || "")) {
        // Database hasn't had the focus/priority migration yet: save without those two fields.
        console.warn("focus/priority columns missing, run the latest SQL migration. Saving without them.");
        ({ error: de } = await supabase
          .from("test_cases")
          .insert(ve.map(({ focus: N, priority: G, ...Q }) => Q)));
      }
      if (de) {
        throw de;
      }
      // Rows from the sheet's "Missing or other" tab, if it had any (needs add-other-findings.sql).
      let ofRows = Q.flatMap((N) => N.otherFindings || []).map((N) => ({ ...N, session_id: P.id }));
      if (ofRows.length) {
        let { error: ofErr } = await supabase.from("other_findings").insert(ofRows);
        if (ofErr) console.warn("Other findings weren’t imported (run add-other-findings.sql first):", ofErr.message);
      }
      t(P);
    } catch (P) {
      console.error("Create session failed:", P);
      j(P.message || String(P));
      T(false);
    }
  };
  return (
    <div className="min-h-screen bg-gray-950">
      <header className="px-8 py-5 border-b border-gray-800 bg-gray-950/60 backdrop-blur sticky top-0 z-10">
        <div className="max-w-3xl mx-auto flex items-center gap-3">
          <button
            onClick={e}
            className="p-1.5 hover:bg-gray-800 rounded-sm text-gray-400 hover:text-gray-200"
          >
            <ArrowLeft className="w-4 h-4" />
          </button>
          <div className="font-bold text-gray-100">New session</div>
        </div>
      </header>
      <main className="max-w-3xl mx-auto px-8 py-10 space-y-5">
        <AdminCard title="Session name" desc="What everyone sees at the top of the session.">
          <input
            type="text"
            value={a}
            onChange={(P) => r(P.target.value)}
            placeholder="e.g. Q2 2026 UAT, Customisation Module"
            aria-label="Session name"
            className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent"
          />
        </AdminCard>
        <AdminCard
          title="Test cases"
          desc="Drop your test plan file, or import it from a Google Sheets link."
          action={
            <button
              type="button"
              onClick={F}
              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-sm text-[11px] font-medium border transition-colors ${M ? "bg-emerald-950/50 border-emerald-700 text-emerald-200" : "bg-gray-800 border-gray-700 text-gray-300 hover:bg-gray-700 hover:text-emerald-200 hover:border-emerald-700"}`}
              title="Copy a prompt for Claude or ChatGPT that writes a test plan spreadsheet (.xlsx) this app can import"
            >
              {M ? (
                <Fragment>
                  <Check className="w-3 h-3" /> Prompt copied
                </Fragment>
              ) : (
                <Fragment>
                  <Copy className="w-3 h-3" /> Don't have a sheet? Copy AI prompt
                </Fragment>
              )}
            </button>
          }
        >
          <div>
          <div
            onClick={() => V.current?.click()}
            onDragOver={(P) => {
              P.preventDefault();
              P.currentTarget.classList.add("border-emerald-500", "bg-emerald-950/20");
            }}
            onDragLeave={(P) => {
              P.currentTarget.classList.remove("border-emerald-500", "bg-emerald-950/20");
            }}
            onDrop={(P) => {
              P.preventDefault();
              P.currentTarget.classList.remove("border-emerald-500", "bg-emerald-950/20");
              xe(P.dataTransfer.files);
            }}
            className="border-2 border-dashed border-gray-700 rounded-sm p-6 text-center cursor-pointer hover:border-gray-600 transition-colors"
          >
            <Download className="w-7 h-7 text-gray-500 mx-auto mb-2" />
            {l ? (
              <div className="text-sm">
                <div className="text-emerald-300 font-medium">{o?.label || o?.name}</div>
                <div className="text-xs text-gray-500 mt-1">
                  {l.testCases.length} test case{l.testCases.length === 1 ? "" : "s"} parsed ·{" "}
                  {l.testers.length} tester{l.testers.length === 1 ? "" : "s"} detected
                </div>
              </div>
            ) : o && Q.length === 0 && !u ? (
              <div className="text-sm text-gray-400">{o.label || o.name}, parsing…</div>
            ) : (
              <div className="text-sm">
                <div className="text-gray-400">Drop files here or click to choose</div>
                <div className="text-xs text-gray-500 mt-1">
                  A CSV, several CSVs, or a whole Google Sheet downloaded as .xlsx (every tab is read)
                </div>
              </div>
            )}
            <input
              ref={V}
              type="file"
              multiple
              accept=".csv,.xlsx,.xlsm,.xls,.ods"
              onChange={(P) => {
                xe(P.target.files);
                P.target.value = "";
              }}
              className="hidden"
            />
          </div>
          <SheetLinkImport
            onFile={(P, url) => {
              setWizSheetUrl(url);
              xe([P]);
            }}
          />
          {l && l.testCases.length > 0 && (
            <div className="mt-3 p-3 border border-gray-800 rounded-sm bg-gray-900/60">
              <ImportedDataSection
                testCases={l.testCases}
                parsed
                heading="What this session will show"
                fixHint="To add something that’s missing, add the column to the sheet and import it again before creating the session."
              />
            </div>
          )}
          {(Q.length > 1 || Q.some((P) => P.skipped)) && (
            <div className="mt-2 border border-gray-800 rounded-sm divide-y divide-gray-800 overflow-hidden">
              <div className="flex items-center justify-between px-3 py-2 bg-gray-900/60 text-[11px] text-gray-400">
                <span>
                  {Q.filter((P) => P.include).length} of {Q.filter((P) => !P.skipped).length} tab
                  {Q.filter((P) => !P.skipped).length === 1 ? "" : "s"} included
                </span>
                <span className="text-gray-500">Tab name is used as the Module when there's no Module column</span>
              </div>
              {Q.map((P) => {
                let X = !!P.readmeText && P === Q.find((N) => N.readmeText);
                let ve = X ? useReadme : !!P.include;
                return (
                  <label
                    key={P.key}
                    className={`flex items-center gap-3 px-3 py-2 text-sm ${P.skipped && !X ? "opacity-50 cursor-not-allowed" : "cursor-pointer hover:bg-gray-800/50"}`}
                  >
                    <input
                      type="checkbox"
                      checked={ve}
                      disabled={!!P.skipped && !X}
                      onChange={() => (X ? setUseReadme(!useReadme) : toggleImportSource(P.key))}
                      className="accent-emerald-500 w-4 h-4 flex-shrink-0"
                    />
                    <span className={`flex-1 truncate ${ve ? "text-gray-100" : "text-gray-400"}`}>{P.name}</span>
                    <span className="text-xs text-gray-500 flex-shrink-0 text-right">
                      {X ? (
                        <span className={ve ? "text-sky-300" : "text-gray-500"}>
                          {ve ? "Read me for testers" : "Read me · not used"}
                        </span>
                      ) : P.skipped ? (
                        P.skipped
                      ) : (
                        `${P.testCases.length} test${P.testCases.length === 1 ? "" : "s"}${P.hidden ? " · hidden tab" : ""}`
                      )}
                    </span>
                  </label>
                );
              })}
            </div>
          )}
          {l?.duplicateIds?.length > 0 && (
            <div className="mt-2 p-2.5 bg-amber-950/30 border border-amber-800/60 rounded-sm text-xs text-amber-200">
              Heads up: {l.duplicateIds.length} test ID{l.duplicateIds.length === 1 ? " appears" : "s appear"} more
              than once ({l.duplicateIds.slice(0, 5).join(", ")}
              {l.duplicateIds.length > 5 ? ", …" : ""}). They'll still import, but may be confusing for testers.
            </div>
          )}
          <div className="mt-2 text-[11px] leading-relaxed space-y-1">
            <div className="text-gray-500">
              <span className="font-semibold text-emerald-400">Required: </span>
              <span className="font-mono text-gray-300">ID, Title (or Test), Steps</span>
            </div>
            <div className="text-gray-500">
              <span className="font-semibold text-gray-400">Recommended: </span>
              <span className="font-mono text-gray-400">
                Module (otherwise the tab or file name is used), Feature, Pre-conditions, Test Data, Expected
                Result, Downstream Check, Edge Case, Dev Branch Name, Tester
              </span>
            </div>
            <div className="text-gray-500">
              Tip: name the tester column{" "}
              <span className="font-mono text-gray-400">Tester [1 - Alice, 2 - Bob]</span> to auto-map
              initials to names.
            </div>
          </div>
          {u && (
            <div className="mt-2 p-3 bg-red-950/40 border border-red-800 rounded-sm text-xs text-red-300">
              {u}
            </div>
          )}
          </div>
        </AdminCard>
        <AdminCard title="People and access" desc="Who's testing, who's fixing, and the codes they enter to get in.">
        <div>
          <label className="block text-xs font-medium text-gray-400 mb-1.5">
            Testers{" "}
            {c.length > 0 && <span className="normal-case font-normal text-gray-500">({c.length})</span>}
          </label>
          <div className="text-[11px] text-gray-500 mb-2">
            Auto-filled from the CSV's tester column. Add or remove as needed.
          </div>
          <NameChipList items={c} onRemove={(P) => p(c.filter((X, ve) => ve !== P))} />
          <div className="flex gap-2 mt-2">
            <input
              type="text"
              value={_}
              onChange={(P) => S(P.target.value)}
              onKeyDown={(P) => {
                if (P.key === "Enter") {
                  P.preventDefault();
                  $();
                }
              }}
              placeholder="Tester name"
              className="flex-1 px-3 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-sm focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent"
            />
            <button
              onClick={$}
              disabled={!_.trim()}
              className="px-3 py-1.5 bg-gray-800 text-gray-100 text-sm font-medium rounded-sm hover:bg-gray-700 disabled:opacity-50 disabled:cursor-not-allowed"
            >
              Add
            </button>
          </div>
          <NameSuggestions
            suggestions={Ce}
            hiddenCount={B.length}
            onAdd={(P) => {
              if (!c.includes(P)) {
                p([...c, P]);
              }
            }}
            onHide={pe}
            onRestoreHidden={Y}
          />
        </div>
        <div>
          <label className="block text-xs font-medium text-gray-400 mb-1.5">
            Developers{" "}
            {h.length > 0 && <span className="normal-case font-normal text-gray-500">({h.length})</span>}
          </label>
          <div className="text-[11px] text-gray-500 mb-2">
            People who'll receive the dev report. Each can mark items done independently.
          </div>
          <NameChipList items={h} onRemove={(P) => b(h.filter((X, ve) => ve !== P))} />
          <div className="flex gap-2 mt-2">
            <input
              type="text"
              value={I}
              onChange={(P) => x(P.target.value)}
              onKeyDown={(P) => {
                if (P.key === "Enter") {
                  P.preventDefault();
                  H();
                }
              }}
              placeholder="Developer name"
              className="flex-1 px-3 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-sm focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent"
            />
            <button
              onClick={H}
              disabled={!I.trim()}
              className="px-3 py-1.5 bg-gray-800 text-gray-100 text-sm font-medium rounded-sm hover:bg-gray-700 disabled:opacity-50 disabled:cursor-not-allowed"
            >
              Add
            </button>
          </div>
          <NameSuggestions
            suggestions={be}
            hiddenCount={he.length}
            onAdd={(P) => {
              if (!h.includes(P)) {
                b([...h, P]);
              }
            }}
            onHide={me}
            onRestoreHidden={fe}
          />
        </div>
        <div className="grid grid-cols-2 gap-4 pt-4 border-t border-gray-800">
          <CodeField label="Tester access code" value={g} onChange={v} onRegen={() => v(randomCode())} required={testerCodeReq} onRequiredChange={setTesterCodeReq} />
          <CodeField label="Developer access code" value={k} onChange={C} onRegen={() => C(randomCode())} required={devCodeReq} onRequiredChange={setDevCodeReq} />
        </div>
        </AdminCard>
        <AdminCard title="Optional extras" desc="You can change these later in the session's settings.">
        <SampleFilesPicker files={sampleFiles} setFiles={setSampleFiles} />
        <div>
          <label className="block text-xs font-medium text-gray-400 mb-1.5">
            Path chip prefix <span className="normal-case font-normal text-gray-500">(optional)</span>
          </label>
          <input
            type="text"
            value={m}
            onChange={(P) => f(P.target.value)}
            placeholder="https://localhost:3000"
            autoCapitalize="off"
            autoComplete="off"
            spellCheck="false"
            className={`w-full px-3 py-1.5 text-sm font-mono bg-gray-950 border rounded-sm text-gray-100 placeholder-gray-500 focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent ${m ? "border-emerald-800" : "border-gray-800"}`}
          />
          <div className="text-[11px] text-gray-500 mt-1.5 leading-relaxed">
            {m ? (
              <Fragment>
                Path chips like <span className="font-mono text-gray-400">/escalations</span> will become
                clickable links to{" "}
                <span className="text-emerald-400 font-mono break-all">
                  {m.trim().replace(/\/+$/, "")}/escalations
                </span>
                . Testers and developers can override this in their own Options.
              </Fragment>
            ) : (
              <Fragment>
                Leave blank to fall back to{" "}
                <span className="font-mono text-gray-500">https://localhost:3000</span>. Path chips like{" "}
                <span className="font-mono text-gray-400">/escalations</span> become clickable links to that
                prefix. Testers and developers can override in their own Options.
              </Fragment>
            )}
          </div>
        </div>
        </AdminCard>
        {A && (
          <div className="p-3 bg-red-950/40 border border-red-800 rounded-sm text-sm text-red-300">
            <strong>Create failed:</strong> {A}
          </div>
        )}
        <div className="flex items-center gap-3 pt-2">
          <button
            onClick={te}
            disabled={!K}
            className="px-5 py-2.5 bg-emerald-600 text-gray-950 text-sm font-bold rounded-sm hover:bg-emerald-500 disabled:bg-gray-800 disabled:text-gray-500 disabled:cursor-not-allowed"
          >
            {w ? "Creating session…" : "Create session"}
          </button>
          <button onClick={e} className="px-4 py-2.5 text-sm text-gray-400 hover:text-gray-200">
            Cancel
          </button>
        </div>
      </main>
    </div>
  );
}
function NameChipList({ items: e, onRemove: t }) {
  if (e.length === 0) {
    return null;
  } else {
    return (
      <div className="flex flex-wrap gap-1.5">
        {e.map((a, r) => (
          <span
            className="inline-flex items-center gap-1.5 px-2.5 py-1 bg-gray-950 border border-gray-800 rounded-sm text-xs text-gray-200"
            key={r}
          >
            {a}
            <button
              onClick={() => t(r)}
              className="text-gray-500 hover:text-red-400 leading-none"
              aria-label={`Remove ${a}`}
            >
              ×
            </button>
          </span>
        ))}
      </div>
    );
  }
}
function NameSuggestions({ suggestions: e, hiddenCount: t, onAdd: a, onHide: r, onRestoreHidden: o }) {
  if (e.length === 0 && t === 0) {
    return null;
  } else {
    return (
      <div className="mt-3">
        <div className="flex items-center justify-between mb-1.5">
          <div className="text-[10px] text-gray-500 font-semibold">
            From previous sessions
          </div>
          {t > 0 && (
            <button
              onClick={o}
              className="text-[10px] text-gray-500 hover:text-gray-300"
              title="Bring back names you previously hid"
            >
              Restore {t} hidden
            </button>
          )}
        </div>
        {e.length > 0 ? (
          <div className="flex flex-wrap gap-1.5">
            {e.map((s) => (
              <div
                className="inline-flex items-stretch bg-gray-900 border border-gray-700 rounded-sm overflow-hidden"
                key={s}
              >
                <button
                  onClick={() => a(s)}
                  className="px-2 py-1 text-xs text-gray-300 hover:text-emerald-300 hover:bg-gray-800 inline-flex items-center gap-1"
                  title={`Add ${s}`}
                >
                  <Plus className="w-3 h-3" />
                  {s}
                </button>
                <button
                  onClick={() => r(s)}
                  className="px-1.5 text-gray-600 hover:text-red-400 hover:bg-gray-800 border-l border-gray-700 inline-flex items-center"
                  title="Hide this suggestion (won't show again on new sessions)"
                  aria-label={`Hide ${s} from suggestions`}
                >
                  <X className="w-3 h-3" />
                </button>
              </div>
            ))}
          </div>
        ) : (
          <div className="text-[11px] text-gray-600 italic">
            All previous names are already added or hidden.
          </div>
        )}
      </div>
    );
  }
}
function CodeSwitch({ on: e, onChange: t, label: a }) {
  return (
    <button
      type="button"
      role="switch"
      aria-checked={e}
      aria-label={a}
      onClick={() => t(!e)}
      className={`relative inline-flex h-5 w-9 flex-shrink-0 items-center rounded-sm border transition-colors ${e ? "bg-emerald-600 border-emerald-500" : "bg-gray-800 border-gray-700"}`}
    >
      <span className={`inline-block h-3.5 w-3.5 rounded-[1px] shadow transition-transform ${e ? "bg-gray-950 translate-x-[18px]" : "bg-white translate-x-[2px]"}`} />
    </button>
  );
}
function CodeField({ label: e, value: t, onChange: a, onRegen: r, required: q = true, onRequiredChange: rq }) {
  return (
    <div>
      <div className="flex items-center justify-between gap-2 mb-1.5">
        <label className="block text-xs font-medium text-gray-400">{e}</label>
        {rq && (
          <span className="flex items-center gap-2 text-[11px] text-gray-500">
            {q ? "On" : "Off"}
            <CodeSwitch on={q} onChange={rq} label={`${e} required`} />
          </span>
        )}
      </div>
      {!q ? (
        <div className="px-3 py-2 bg-gray-900 border border-dashed border-gray-700 text-gray-500 text-xs text-center rounded-sm leading-[1.75rem]">
          No code needed, they just pick their name
        </div>
      ) : (
      <div className="flex gap-2">
        <input
          type="text"
          inputMode="numeric"
          pattern={"\\d{4}"}
          maxLength={4}
          value={t}
          onChange={(o) => a(o.target.value.replace(/\D/g, "").slice(0, 4))}
          className="flex-1 px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 font-mono text-lg tracking-widest text-center rounded-sm focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent"
        />
        <button
          onClick={r}
          className="px-2.5 bg-gray-800 text-gray-400 hover:text-gray-100 rounded-sm"
          title="Generate new code"
        >
          <RotateCcw className="w-4 h-4" />
        </button>
      </div>
      )}
    </div>
  );
}
function SessionCreatedScreen({ session: e, onDone: t }) {
  let a = sessionUrl(e.id);
  return (
    <div className="min-h-screen bg-gray-950">
      <header className="px-8 py-5 border-b border-gray-800 bg-gray-950/60 backdrop-blur">
        <div className="max-w-3xl mx-auto flex items-center gap-3">
          <button
            onClick={t}
            className="p-1.5 hover:bg-gray-800 rounded-sm text-gray-400 hover:text-gray-200"
          >
            <ArrowLeft className="w-4 h-4" />
          </button>
          <div className="font-bold text-gray-100">{e.name}</div>
        </div>
      </header>
      <main className="max-w-3xl mx-auto px-8 py-10">
        <div className="mb-8 flex items-center gap-3">
          <div className="w-10 h-10 bg-emerald-900/50 border border-emerald-700 rounded-sm flex items-center justify-center">
            <Check className="w-5 h-5 text-emerald-400" />
          </div>
          <div>
            <h2 className="text-lg font-bold text-gray-100">Session ready</h2>
            <p className="text-xs text-gray-500">
              One link covers everyone, recipients pick their role on arrival and enter the matching code
              below.
            </p>
          </div>
        </div>
        <ShareLinksPanel
          url={a}
          testerCode={e.tester_code}
          devCode={e.developer_code}
          testerCodeOff={!testerCodeOn(e)}
          devCodeOff={!devCodeOn(e)}
          testers={e.testers || []}
          developers={e.developers || []}
        />
        <div className="mt-4">
          <div className="text-xs text-gray-400 mb-2">Direct role links (skip the role picker)</div>
          <div className="space-y-2">
            <CopyUrlRow label="Tester link" url={portalUrl("tester", e.id)} />
            <CopyUrlRow label="Developer link" url={portalUrl("dev", e.id)} />
          </div>
        </div>
        <div className="mt-8">
          <button
            onClick={t}
            className="px-4 py-2 bg-gray-800 text-gray-100 text-sm font-medium rounded-sm hover:bg-gray-700"
          >
            Back to sessions
          </button>
        </div>
      </main>
    </div>
  );
}
function ShareLinksPanel({ url: e, testerCode: t, devCode: a, testerCodeOff: tOff, devCodeOff: dOff, testers: r, developers: o }) {
  let [s, l] = useState(null);
  let i = async (u, d) => {
    try {
      await navigator.clipboard.writeText(u);
      l(d);
      setTimeout(() => l(null), 1500);
    } catch {}
  };
  return (
    <div className="p-5 bg-gray-900/60 border border-gray-800 rounded-sm">
      <div className="text-xs font-semibold text-emerald-400 mb-3">
        Shareable link
      </div>
      <div className="flex gap-2 mb-4">
        <input
          readOnly={true}
          value={e}
          className="flex-1 px-2 py-1.5 bg-gray-950 border border-gray-800 text-gray-300 text-xs rounded-sm font-mono"
        />
        <button
          onClick={() => i(e, "url")}
          className="px-2.5 py-1.5 bg-gray-800 text-gray-100 text-xs font-medium rounded-sm hover:bg-gray-700 flex items-center gap-1.5"
        >
          <Copy className="w-3 h-3" /> {s === "url" ? "Copied!" : "Copy"}
        </button>
      </div>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
        <AccessCodeCard
          label="Tester code"
          code={t}
          off={tOff}
          people={r}
          copied={s === "testerCode"}
          onCopy={() => i(t, "testerCode")}
        />
        <AccessCodeCard
          label="Developer code"
          code={a}
          off={dOff}
          people={o}
          copied={s === "devCode"}
          onCopy={() => i(a, "devCode")}
        />
      </div>
    </div>
  );
}
function AccessCodeCard({ label: e, code: t, off: f, people: a, copied: r, onCopy: o }) {
  return (
    <div className="p-3 bg-gray-950 border border-gray-800 rounded-sm">
      <div className="flex items-center justify-between mb-2">
        <div className="text-[10px] text-gray-400 font-semibold">{e}</div>
        <div className="text-[10px] text-gray-500">
          {a.length} {a.length === 1 ? "person" : "people"}
        </div>
      </div>
      {f ? (
        <div className="px-3 py-2 mb-2 bg-gray-900 border border-dashed border-gray-700 text-gray-500 text-xs rounded-sm text-center">
          Off, no code needed
        </div>
      ) : (
      <div className="flex items-center gap-2 mb-2">
        <div className="px-3 py-1.5 bg-gray-900 border border-gray-800 text-gray-100 font-mono text-lg tracking-widest rounded-sm flex-1 text-center">
          {t}
        </div>
        <button
          onClick={o}
          className="px-2 py-1.5 bg-gray-800 text-gray-100 text-xs font-medium rounded-sm hover:bg-gray-700 flex items-center gap-1"
          title="Copy code"
        >
          <Copy className="w-3 h-3" /> {r ? "Copied!" : "Copy"}
        </button>
      </div>
      )}
      {a.length > 0 ? (
        <div className="flex flex-wrap gap-1">
          {a.map((s, l) => (
            <span
              className="text-[10px] px-1.5 py-0.5 bg-gray-900 border border-gray-800 rounded-sm text-gray-400"
              key={l}
            >
              {s}
            </span>
          ))}
        </div>
      ) : (
        <div className="text-[10px] text-gray-600 italic">No names assigned</div>
      )}
    </div>
  );
}
function CopyUrlRow({ label: e, url: t }) {
  let [a, r] = useState(false);
  return (
    <div className="flex items-center gap-2 text-xs">
      <span className="text-[10px] text-gray-500 font-semibold w-24 flex-shrink-0">
        {e}
      </span>
      <input
        readOnly={true}
        value={t}
        className="flex-1 px-2 py-1 bg-gray-950 border border-gray-800 text-gray-400 rounded-sm font-mono"
      />
      <button
        onClick={async () => {
          try {
            await navigator.clipboard.writeText(t);
            r(true);
            setTimeout(() => r(false), 1500);
          } catch {}
        }}
        className="px-2 py-1 bg-gray-800 text-gray-300 rounded-sm hover:bg-gray-700 flex items-center gap-1"
      >
        <Copy className="w-3 h-3" /> {a ? "Copied" : "Copy"}
      </button>
    </div>
  );
}
// below this width the side panel becomes a slide-in drawer.
var MOBILE_BREAKPOINT = 860;
function useIsMobile(e = 768) {
  let [t, a] = useState(() => typeof window !== "undefined" && window.innerWidth < e);
  useEffect(() => {
    let r = () => a(window.innerWidth < e);
    window.addEventListener("resize", r);
    return () => window.removeEventListener("resize", r);
  }, [e]);
  return t;
}
function useBaseUrlState(e, t) {
  let a = `uat-pro-baseurl-${e}`;
  let r = "https://localhost:3000";
  let o = () => (t && t.trim()) || r;
  let s = () => {
    try {
      return localStorage.getItem(a);
    } catch {
      return null;
    }
  };
  let [l, i] = useState(s);
  useEffect(() => {
    i(s());
  }, [a]);
  return [
    l !== null ? l : o(),
    (p) => {
      let h = (p || "").trim();
      i(h);
      try {
        localStorage.setItem(a, h);
      } catch {}
    },
    l !== null,
    () => {
      i(null);
      try {
        localStorage.removeItem(a);
      } catch {}
    },
  ];
}
function useSidebarArrowNav(e, t, a) {
  useEffect(() => {
    let r = (o) => {
      // ↓ = next test, ↑ = previous.
      let down = o.key === "ArrowDown";
      let up = o.key === "ArrowUp";
      if (!down && !up) {
        return;
      }
      let s = o.target?.tagName;
      if (
        s === "INPUT" ||
        s === "TEXTAREA" ||
        s === "SELECT" ||
        o.target?.isContentEditable ||
        document.querySelector(".fixed.inset-0.z-50") ||
        e.length === 0
      ) {
        return;
      }
      o.preventDefault();
      let l = e.findIndex((u) => u.id === t);
      let i;
      if (l === -1) {
        i = down ? 0 : e.length - 1;
      } else if (down) {
        i = Math.min(l + 1, e.length - 1);
      } else {
        i = Math.max(l - 1, 0);
      }
      if (i !== l) {
        a(e[i].id);
      }
    };
    window.addEventListener("keydown", r);
    return () => window.removeEventListener("keydown", r);
  }, [e, t, a]);
  useEffect(() => {
    if (!t) {
      return;
    }
    let r = document.querySelector(`[data-tc-id="${t}"]`);
    if (r && r.scrollIntoView) {
      r.scrollIntoView({
        block: "nearest",
      });
    }
  }, [t]);
}
function DesktopOnlyNotice({ onContinueAnyway: e }) {
  return (
    <div className="min-h-screen flex items-center justify-center bg-gray-950 p-6">
      <div className="max-w-sm w-full bg-gray-900/60 border border-gray-800 rounded-sm p-7 text-center">
        <div className="w-12 h-12 mx-auto mb-3 bg-emerald-900/40 border border-emerald-800 rounded-sm flex items-center justify-center">
          <Monitor className="w-6 h-6 text-emerald-300" />
        </div>
        <div className="text-xs text-emerald-400 mb-2">UAT Collaborator</div>
        <h2 className="text-lg font-bold text-gray-100 mb-2">Best on desktop</h2>
        <p className="text-sm text-gray-400 leading-relaxed">
          This portal is built for larger screens, running through steps, reviewing screenshots, and
          switching between cases needs the sidebar visible alongside the detail pane.
        </p>
        <p className="text-xs text-gray-500 mt-4">
          Open this same link on a laptop or desktop browser to continue.
        </p>
        <button
          onClick={e}
          className="mt-5 text-[11px] text-gray-600 hover:text-gray-400 underline-offset-2 hover:underline"
        >
          Continue anyway
        </button>
      </div>
    </div>
  );
}
function PortalPicker({ sessionId: e }) {
  let [t, a] = useState("loading");
  let [r, o] = useState(null);
  let [s, l] = useState(null);
  let i = useIsMobile();
  let [u, d] = useState(false);
  useEffect(() => {
    if (!e) {
      a("notfound");
      return;
    }
    let p = false;
    (async () => {
      let h = null;
      let b = null;
      try {
        h = await loadSessionEntry(e);
      } catch (err) {
        b = err;
      }
      if (!p) {
        if (b || !h) {
          a("notfound");
          return;
        }
        o(h);
        // Already signed in here (e.g. a reload, or a shared test link): reopen that role.
        let saved = { tester: false, dev: false };
        let last = null;
        try {
          saved.tester = !!JSON.parse(localStorage.getItem(`uat-pro-tester-${e}`) || "{}").name;
          saved.dev = !!JSON.parse(localStorage.getItem(`uat-pro-dev-${e}`) || "{}").name;
          last = localStorage.getItem(LAST_ROLE_KEY(e));
        } catch {}
        let role = (saved.tester || saved.dev) && !wantsPicker(window.location.search) ? autoRole({ access: await myAccess(e).catch(() => []), saved, last }) : null;
        if (p) return;
        if (role) {
          window.history.replaceState(null, "", withDeepLink(portalUrl(role, e)));
          l(role);
        }
        a("choose");
      }
    })();
    return () => {
      p = true;
    };
  }, [e]);
  let c = (p) => {
    window.history.replaceState(null, "", withDeepLink(portalUrl(p, e)));
    l(p);
  };
  if (s === "tester") {
    return <TesterEntry sessionId={e} />;
  } else if (s === "dev") {
    return <DevEntry sessionId={e} />;
  } else if (false && i && !u) {
    return <DesktopOnlyNotice onContinueAnyway={() => d(true)} />;
  } else if (t === "loading") {
    return <Notice>Loading session…</Notice>;
  } else if (t === "notfound") {
    return <Notice variant="error">Session not found. Check the link with the admin.</Notice>;
  } else {
    return <OnePageSignIn session={r} sessionId={e} onEnter={c} />;
  }
}
// One page to sign in: pick your role, enter the code (if it's on), then pick or add your name.
// Saves the sign-in the same way the separate screens did, then opens the portal.
function OnePageSignIn({ session, sessionId, onEnter, initialRole = null }) {
  let [role, setRole] = useState(initialRole); // "tester" | "dev"
  let [code, setCode] = useState("");
  let [codeErr, setCodeErr] = useState("");
  let [picked, setPicked] = useState(null);
  let [newName, setNewName] = useState("");
  let [addErr, setAddErr] = useState("");
  let [busy, setBusy] = useState(false);
  let wide = !useIsMobile(768);
  let isTester = role === "tester";
  let codeOn = role ? (isTester ? testerCodeOn(session) : devCodeOn(session)) : false;
  let field = isTester ? "testers" : "developers";
  let names = role ? session[field] || [] : [];
  let storageKey = isTester ? `uat-pro-tester-${sessionId}` : `uat-pro-dev-${sessionId}`;
  let pickRole = (r) => {
    setRole(r);
    setPicked(null);
    setCode("");
    setCodeErr("");
    setAddErr("");
  };
  // The database checks the code (the browser never sees the real one) and, when it's right,
  // lets this browser into the session. Sessions without a code still go through it to be let in.
  let codeOk = async () => {
    if (codeOn && !code.trim()) {
      setCodeErr("Enter the access code first.");
      return false;
    }
    setBusy(true);
    try {
      if (await joinSession(sessionId, role, codeOn ? code.trim() : null)) return true;
      setCodeErr(codeOn ? "Wrong code. Double-check what your admin sent." : "Couldn’t open this session. Reload and try again.");
    } catch (err) {
      setCodeErr(err.message);
    } finally {
      setBusy(false);
    }
    return false;
  };
  let enter = (name) => {
    try {
      localStorage.setItem(storageKey, JSON.stringify({ name }));
    } catch {}
    onEnter(role);
  };
  let join = async () => {
    let n = tidyNameCase(newName.trim().replace(/\s+/g, " "));
    if (n.length < 2) return setAddErr("Enter your name (at least 2 letters).");
    if (n.length > 40) return setAddErr("Keep it under 40 characters.");
    if (!(await codeOk())) return;
    let match = names.find((x) => String(x).trim().toLowerCase() === n.toLowerCase());
    if (match) return enter(match);
    setBusy(true);
    setAddErr("");
    try {
      let res = await addSelfToRoster(sessionId, field, n);
      enter(res.name);
    } catch (err) {
      setAddErr(err?.message || "Couldn’t add your name. Try again.");
      setBusy(false);
    }
  };
  let roleBtn = (r, label, sub, Icon) => (
    <button
      onClick={() => pickRole(r)}
      aria-pressed={role === r}
      className={`flex items-center gap-3 p-3.5 border rounded-sm text-left transition-colors ${role === r ? "bg-green-500/10 border-green-500" : "bg-gray-950 border-gray-800 hover:border-gray-600"}`}
    >
      <Icon className={`w-6 h-6 flex-shrink-0 ${role === r ? "text-green-400" : "text-gray-500"}`} />
      <span className="min-w-0">
        <span className="block text-sm font-medium text-gray-100">{label}</span>
        <span className="block text-[11px] text-gray-500">{sub}</span>
      </span>
    </button>
  );
  let inputCls = "w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-sm focus:outline-none focus:border-gray-600";
  return (
    <div className="min-h-screen flex items-center justify-center bg-gray-950 p-6" style={LOGIN_GRID_BG}>
      <div className={`w-full ${wide ? "max-w-2xl" : "max-w-md"} bg-gray-900 border border-gray-800 rounded-sm p-6 sm:p-7`}>
        <div className="text-xs text-gray-500 mb-1">UAT session</div>
        <h1 className="text-xl font-bold text-gray-100 mb-5">{session.name}</h1>
        <div className="text-xs font-medium text-gray-400 mb-2">I’m a…</div>
        <div className="grid grid-cols-2 gap-2">
          {roleBtn("tester", "Tester", "Run the tests and report", Users)}
          {roleBtn("dev", "Developer", "Review findings, mark fixes", GitBranch)}
        </div>
        {role && (
          <div className="mt-5 space-y-5">
            {codeOn && (
              <div>
                <label className="block text-xs font-medium text-gray-400 mb-1.5">Access code</label>
                <input
                  value={code}
                  onChange={(ev) => {
                    setCode(ev.target.value.replace(/\D/g, "").slice(0, 8));
                    setCodeErr("");
                  }}
                  inputMode="numeric"
                  autoComplete="one-time-code"
                  placeholder="Code from your admin"
                  className={`${inputCls} ${wide ? "max-w-[240px]" : ""} font-mono tracking-widest`}
                />
                {codeErr && <div className="mt-1.5 text-xs text-red-300">{codeErr}</div>}
              </div>
            )}
            <div className={wide ? "grid grid-cols-2 gap-6" : "space-y-5"}>
              <div>
                <div className="text-xs font-medium text-gray-400 mb-2">Pick your name</div>
                {names.length === 0 ? (
                  <div className="text-sm text-gray-500 py-2">No names on the list yet. Add yours.</div>
                ) : (
                  // Compact two-column grid so long lists fit without an inner scroll area.
                  <div className="grid grid-cols-2 gap-1.5">
                    {names.map((n) => (
                      <button
                        key={n}
                        onClick={() => setPicked(n)}
                        aria-pressed={picked === n}
                        aria-label={n}
                        className={`min-w-0 flex items-center gap-1.5 px-3 py-2 border rounded-sm text-left text-sm text-gray-100 transition-colors ${picked === n ? "bg-green-500/10 border-green-500 font-medium" : "bg-gray-950 border-gray-800 hover:border-gray-600"}`}
                      >
                        <span className="flex-1 truncate">{n}</span>
                        {picked === n && <Check className="w-4 h-4 flex-shrink-0 text-green-400" />}
                      </button>
                    ))}
                  </div>
                )}
                {names.length > 0 && (
                  <button
                    onClick={async () => picked && !busy && (await codeOk()) && enter(picked)}
                    disabled={!picked || busy}
                    className="mt-3 w-full px-4 py-2 bg-emerald-600 hover:bg-emerald-500 text-gray-950 text-sm font-medium rounded-sm disabled:bg-gray-800 disabled:text-gray-500"
                  >
                    {picked ? `Continue as ${picked}` : "Pick your name"}
                  </button>
                )}
              </div>
              <div className={wide ? "pl-6 border-l border-gray-800" : "pt-5 border-t border-gray-800"}>
                <div className="text-xs font-medium text-gray-400 mb-2">Not on the list? Add your name</div>
                <div className="flex gap-2">
                  <input
                    value={newName}
                    maxLength={40}
                    onChange={(ev) => {
                      setNewName(ev.target.value);
                      setAddErr("");
                    }}
                    onKeyDown={(ev) => ev.key === "Enter" && join()}
                    placeholder="Alex Tan"
                    className={`${inputCls} flex-1 min-w-0`}
                  />
                  <button onClick={join} disabled={busy} className="px-4 py-2 bg-gray-800 hover:bg-gray-700 border border-gray-700 text-gray-100 text-sm font-medium rounded-sm disabled:opacity-60">
                    {busy ? "Adding…" : "Join"}
                  </button>
                </div>
                {addErr && <div className="mt-1.5 text-xs text-red-300">{addErr}</div>}
                <div className="mt-1.5 text-[11px] text-gray-500">Use the name your team knows you by. It’s added to this session’s list.</div>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
// Opening a tester/dev link: go straight in if this browser was already let in (database says so) and
// its saved name is on the list; otherwise show the sign-in with only what session_entry() shares.
var loadPortalEntry = async (sessionId, role, storageKey, listField) => {
  let roles = await myAccess(sessionId);
  if (roles.includes(role) || roles.includes("admin")) {
    let { data } = await supabase.from("sessions").select("*").eq("id", sessionId).maybeSingle();
    if (data) {
      let v = {};
      try {
        v = JSON.parse(localStorage.getItem(storageKey) || "{}");
      } catch {}
      if (v.name && (data[listField] || []).includes(v.name)) {
        let { data: rk } = await supabase.rpc("session_report_key", { sid: sessionId });
        return { state: "ready", session: { ...data, report_key: rk || null }, name: v.name };
      }
    }
  }
  let entry = await loadSessionEntry(sessionId);
  return entry ? { state: "code", session: entry } : { state: "notfound" };
};
function TesterEntry({ sessionId: e }) {
  let [t, a] = useState("loading");
  let [r, o] = useState(null);
  let [s, l] = useState(null);
  let [i, u] = useState("");
  let d = useIsMobile();
  let [c, p] = useState(false);
  useEffect(() => {
    if (!e) {
      a("notfound");
      return;
    }
    let I = false;
    (async () => {
      let res;
      try {
        res = await loadPortalEntry(e, "tester", `uat-pro-tester-${e}`, "testers");
      } catch {
        res = { state: "notfound" };
      }
      if (!I) {
        if (res.state === "notfound") {
          a("notfound");
          return;
        }
        o(res.session);
        if (res.state === "ready") l(res.name);
        a(res.state);
      }
    })();
    return () => {
      I = true;
    };
  }, [e]);
  let h = (I) => {
    if (I === r.tester_code) {
      u("");
      a("name");
    } else {
      u("Wrong code. Double-check what your admin sent.");
    }
  };
  let b = (I) => {
    try {
      localStorage.setItem(
        `uat-pro-tester-${e}`,
        JSON.stringify({
          code: testerCodeOn(r) ? r.tester_code : null,
          name: I,
        }),
      );
    } catch {}
    l(I);
    a("ready");
  };
  let _ = () => {
    try {
      localStorage.removeItem(`uat-pro-tester-${e}`);
    } catch {}
    navigateTo(window.location.pathname + pickerAddress(e));
  };
  // the portals work on phones, so no "Best on desktop" stop.
  if (false && d && !c) {
    return <DesktopOnlyNotice onContinueAnyway={() => p(true)} />;
  }
  if (t === "loading") {
    return <Notice>Loading session…</Notice>;
  }
  if (t === "notfound") {
    return (
      <Notice variant="error">Session not found. The link may be wrong, or the session was deleted.</Notice>
    );
  }
  // Direct tester link: the same one-page sign-in as the session link, with Tester already chosen.
  // It saves the sign-in itself; reloading picks it up (and the latest name list).
  if (t === "code" || t === "name") {
    return (
      <OnePageSignIn
        session={r}
        sessionId={e}
        initialRole="tester"
        onEnter={(role) => (role === "tester" ? window.location.reload() : navigateTo(portalUrl("dev", e)))}
      />
    );
  } else {
    return <TesterPortal session={r} myName={s} onLogout={_} />;
  }
}
function Notice({ children: e, variant: t }) {
  let a = t === "error";
  return (
    <div className="min-h-screen flex items-center justify-center bg-gray-950 p-6">
      <div
        className={`max-w-md text-center p-6 rounded-sm border flex flex-col items-center gap-3 ${a ? "border-red-800 bg-red-950/30 text-red-300" : "border-gray-800 bg-gray-900/60 text-gray-300"}`}
      >
        {!a && (
          <div className="w-7 h-7 rounded-full border-2 border-gray-800 border-t-emerald-500 animate-spin" />
        )}
        <div>{e}</div>
      </div>
    </div>
  );
}
// Sign-in screens: a faint square grid behind the box (theme-aware, so it suits light and dark mode).
var LOGIN_GRID_BG = {
  backgroundImage:
    "linear-gradient(rgb(var(--gray-800) / 0.35) 1px, transparent 1px), linear-gradient(90deg, rgb(var(--gray-800) / 0.35) 1px, transparent 1px)",
  backgroundSize: "32px 32px",
  backgroundPosition: "center center",
};
// Sign-in: someone not on the roster can add their own name. Re-reads the latest roster first so two people
// joining at once don't overwrite each other, then saves it on the session.
// Names typed all in lowercase or all in capitals get tidied ("alex tan" / "ALEX TAN" → "Alex Tan").
// Anything with mixed capitals ("McDonald", "van der Berg", "DJ Lee") is kept exactly as typed.
function tidyNameCase(n) {
  let hasLetters = /\p{L}/u.test(n);
  if (!hasLetters) return n;
  let allLower = n === n.toLowerCase();
  let allUpper = n === n.toUpperCase();
  if (!allLower && !allUpper) return n;
  return n.toLowerCase().replace(/(^|[\s\-'’])(\p{L})/gu, (m, sep, ch) => sep + ch.toUpperCase());
}
async function addSelfToRoster(sessionId, field, name) {
  let { data, error } = await supabase.from("sessions").select(field).eq("id", sessionId).single();
  if (error) throw error;
  let list = Array.isArray(data?.[field]) ? data[field] : [];
  let existing = list.find((n) => String(n).trim().toLowerCase() === name.toLowerCase());
  if (existing) return { name: existing, list };
  let next = [...list, name];
  let { error: e2 } = await supabase.from("sessions").update({ [field]: next }).eq("id", sessionId);
  if (e2) throw e2;
  return { name, list: next };
}
var TESTER_STATUSES = [
  {
    value: "Not Tested",
    label: "Not run",
    dot: "bg-gray-500",
    badge: "bg-gray-700 text-gray-300 border-gray-600",
  },
  {
    value: "Pass",
    label: "Pass",
    dot: "bg-green-500",
    badge: "bg-green-900/40 text-green-300 border-green-700",
  },
  {
    value: "Fail",
    label: "Fail",
    dot: "bg-red-500",
    badge: "bg-red-900/40 text-red-300 border-red-700",
  },
  {
    value: "Blocked",
    label: "Blocked",
    dot: "bg-orange-500",
    badge: "bg-orange-900/40 text-orange-300 border-orange-700",
  },
  {
    value: "Needs Review",
    label: "Needs review",
    dot: "bg-yellow-500",
    badge: "bg-yellow-900/40 text-yellow-300 border-yellow-700",
  },
];
// Bug severity (stored in findings.bug_severity). Older findings saved P0/P1/P2 are read as Blocker/Major/Minor.
var SEVERITIES = [
  {
    value: "Blocker",
    description: "Can't continue or wrong data.",
    badge: "bg-red-900/40 text-red-300 border-red-700",
  },
  {
    value: "Major",
    description: "Works badly or confusingly.",
    badge: "bg-orange-900/40 text-orange-300 border-orange-700",
  },
  {
    value: "Minor",
    description: "Noticeable rough edge.",
    badge: "bg-amber-900/40 text-amber-300 border-amber-700",
  },
  {
    value: "Cosmetic",
    description: "Visual detail only.",
    badge: "bg-sky-900/40 text-sky-300 border-sky-700",
  },
];
var LEGACY_SEVERITY = { P0: "Blocker", P1: "Major", P2: "Minor" };
var getSeverity = (e) => {
  if (!e) return null;
  let t = LEGACY_SEVERITY[e] || e;
  return SEVERITIES.find((a) => a.value.toLowerCase() === String(t).toLowerCase()) || null;
};
var severityRank = (e) => {
  let t = getSeverity(e);
  return t ? SEVERITIES.indexOf(t) : 99;
};
var PRO_CSV_PROMPT = `You are writing a User Acceptance Testing (UAT) test plan as a spreadsheet, to be uploaded into a UAT collaboration app. Testers record their results, notes and screenshots in the app, so the spreadsheet holds only the tests and a short guide.

Fill in the project details first:
- What's being tested: [product, release or feature scope]
- Modules to cover: [e.g. "Leads, Quotes, Projects"]
- Testers: [names, e.g. "Alice, Bob, Carol"] or [a number of tester slots, e.g. "4 testers"]
- How to split the work: [A] one Tests tab with a Tester column, or [B] one tab per tester
- Target size: [e.g. "around 50 tests" or "80 to 110 tests per tester"]
- Test site address (optional): [e.g. https://staging.example.com]

OUTPUT: create an Excel file (.xlsx) for me to download. If you can't create files, say so in one line, then output the same content as CSV instead (see the CSV fallback at the end).

TABS
1. "Read me": a short guide for testers, written in plain language. Column A only for the title, headings and paragraphs (one per row; the first row is the title). For a term and its explanation, put the term in column A and the explanation in column B. Cover: what's being tested, the test site address, which accounts or roles to sign in with, any test data testers should create first, and anything to avoid (e.g. settings shared by everyone).
2. Tests:
   - Layout A: one tab named "Tests", with the Tester column saying who runs each test.
   - Layout B: one tab per tester, named exactly "Tester 1", "Tester 2" and so on, each holding only that tester's tests. Leave out the Tester column. The app assigns each tab to its tester and adds "T1", "T2"… to the IDs, so IDs may restart in every tab.
   Don't add other tabs (no summary, results or "other feedback" tabs): the app tracks those itself.

COLUMNS (row 1 of each test tab, with this exact header text). Only ID, Title and Steps are required; include the others when you have something to put in them, and leave a cell empty when nothing applies.
- ID: short and unique within the tab, e.g. LD-01, LD-02, QT-01.
- Module: top-level area, one of the modules above.
- Feature: sub-area within the module, e.g. "Create lead", "Status changes".
- Title: what the tester tries, in a few words. Mention the page's path when a test starts on a specific page, e.g. "Create a lead from /leads/new". Paths starting with "/" become clickable links in the app.
- Tester [1 - Alice, 2 - Bob, 3 - Carol]: Layout A only. Use this exact header format with the real names; each cell is the tester's number. Spread the work evenly.
- Priority: P0 (must work), P1 (important) or P2 (nice to have).
- Focus: a theme testers can filter by, e.g. "Happy path", "Errors", "Permissions", or a chapter like "Ch 2 · Leads".
- Log in as: the role or account to use, e.g. "Owner", "Designer A, then Owner".
- Device: e.g. "desk", "phone 390", "tablet".
- Pre-conditions: what must already be true before starting.
- Test Data: values to use, one "Key: value" per line, e.g. "Client: Tan Residence" then "Budget: 30000".
- Files to use: sample files the test needs, one per line (upload them as the session's sample files).
- Steps: numbered, one step per line in the same cell: "1. Open /leads." "2. Click New lead." "3. Fill in the name and save."
- Expected Result: what the tester should see when it works. When there are several separate things to check, put each on its own line starting with "[ ] " so testers can tick them off one by one.
- Downstream Check: a follow-on effect to verify elsewhere, e.g. "The lead appears on the dashboard".
- Edge Case: an unusual case to try during this test.
- Known issue: a problem that's already known, so testers don't report it again.

RULES
- One row per test, directly under the header row (no blank rows or title rows above it). One row checks one thing.
- Use real line breaks inside cells for steps and checklists. Turn on text wrapping and give the columns readable widths.
- Order tests as a tester would run them: setup first, then the happy path, then errors and edge cases.
- Use the product's real page paths, buttons and labels.

EXAMPLE ROW (Layout A, Tests tab)
ID: LD-01 | Module: Leads | Feature: Create lead | Title: Create a lead from /leads/new | Tester [1 - Alice, 2 - Bob]: 1 | Priority: P0 | Log in as: Owner | Pre-conditions: At least one designer exists | Test Data: "Name: Tan Residence" / "Phone: 8123 4567" (two lines) | Steps: "1. Open /leads/new." / "2. Fill in the name and phone." / "3. Save." (three lines) | Expected Result: "[ ] The lead opens with status New" / "[ ] It appears at the top of /leads" (two lines)

CSV FALLBACK (only if you can't create an .xlsx)
- Write one CSV per tab, each under a line giving its file name: "Tests.csv" (Layout A) or "Tester 1.csv", "Tester 2.csv"… (Layout B). Give the Read me as plain text instead; I'll paste it into the app.
- Same columns and rules. Put quotes around any cell that contains a comma, a line break or a double quote, and use real line breaks inside quoted cells, not the characters \\n.
- Output only the file names and the CSV, with no code fences or commentary.`;
var REGRESSION_STATUSES = ["Fail", "Blocked", "Needs Review"];
var priorityBadgeClass = (e) => {
  switch (e) {
    case "P0":
      return "bg-red-900/40 text-red-300 border-red-700";
    case "P1":
      return "bg-orange-900/40 text-orange-300 border-orange-700";
    case "P2":
      return "bg-yellow-900/40 text-yellow-300 border-yellow-700";
    default:
      return "bg-gray-900 text-gray-300 border-gray-700";
  }
};
var MAX_UPLOAD_BYTES = 10485760;
// ---------------------------------------------------------------------------
// Per-tester findings. Every tester keeps their own result for every test, so the
// findings table holds one row per (test case, tester). In the portals they're
// kept as { [testerName]: { [testCaseId]: finding } }.
// ---------------------------------------------------------------------------
var groupFindingsByTester = (rows) => {
  let o = {};
  (rows || []).forEach((r) => {
    if (!r || !r.tester_name) return;
    (o[r.tester_name] ||= {})[r.test_case_id] = r;
  });
  return o;
};
// Tab order: the session's tester list first, then anyone else who has results
// (e.g. a name that was renamed or removed after they started testing).
var testerTabNames = (sessionTesters, byTester) => {
  let names = (sessionTesters || []).filter(Boolean);
  Object.keys(byTester || {}).forEach((n) => {
    if (n && !names.includes(n)) names.push(n);
  });
  return names;
};
// Applies one realtime change to the grouped findings. `skip(row)` lets the
// tester portal ignore echoes of its own unsaved edits.
var applyFindingEvent = (prev, evt, skip) => {
  let row = evt.new && evt.new.test_case_id ? evt.new : evt.old;
  if (!row || !row.test_case_id || !row.tester_name) return prev;
  let n = row.tester_name;
  if (evt.eventType === "DELETE") {
    if (!prev[n] || !prev[n][row.test_case_id]) return prev;
    let mine = { ...prev[n] };
    delete mine[row.test_case_id];
    return { ...prev, [n]: mine };
  }
  if (skip && skip(row)) return prev;
  return { ...prev, [n]: { ...(prev[n] || {}), [row.test_case_id]: evt.new } };
};
// Tests assigned to a person (Tester column, or their tester tab); empty when nothing is assigned to them.
var assignedTo = (testCases, name) => {
  let k = String(name || "").trim().toLowerCase();
  return testCases.filter((tc) => String(tc.initial_tester || "").trim().toLowerCase() === k);
};
// Progress per tester tab: out of their own share of tests when they have one, else out of all tests.
// The issues count covers everything they marked.
var testerTabStats = (names, byTester, testCases) => {
  let o = {};
  names.forEach((n) => {
    let f = byTester[n] || {};
    let share = assignedTo(testCases, n);
    let scope = share.length ? share : testCases;
    let done = 0;
    let issues = 0;
    scope.forEach((tc) => {
      let st = f[tc.id]?.status || "Not Tested";
      if (st !== "Not Tested") done++;
    });
    testCases.forEach((tc) => {
      if (isIssueStatus(f[tc.id]?.status)) issues++;
    });
    o[n] = { done, issues, total: scope.length };
  });
  return o;
};
// Dev portal: tester tabs ordered by most tests completed (ties keep the session's order).
var sortTabsByDone = (names, byTester, testCases) => {
  let st = testerTabStats(names, byTester, testCases);
  return names
    .map((n, idx) => ({ n, idx }))
    .sort((x, y) => st[y.n].done - st[x.n].done || x.idx - y.idx)
    .map((x) => x.n);
};
// True once the per-tester database update has been run (findings.tester_name exists).
var findingsSchemaReady = async () => {
  let { error } = await supabase.from("findings").select("tester_name").limit(1);
  return !error;
};
var SCHEMA_UPDATE_MESSAGE =
  "This session needs a one-time database update before anyone can keep testing. Ask the admin to run the latest SQL update in Supabase, then reload this page.";
// Spreadsheet-style tabs along the bottom of the tester and dev portals, one per tester.
// ---- Other findings: things testers notice that aren't tied to a test (the sheet's "Missing or other") ----
// One row per finding, oldest first, like a sheet. Testers add and edit their own rows and see everyone's;
// developers reply and set a status. Stored in the other_findings table (see add-other-findings.sql).
var OTHER_TYPES = ["I did this before and can’t find it", "Confusing", "Bug (not in the steps)", "Idea"];
var OTHER_STATUS = [
  ["", "—"],
  ["in_progress", "In progress"],
  ["fixed", "Fixed"],
  ["ready", "Ready to retest"],
];
var OTHER_RETEST = [
  ["", "—"],
  ["fixed_now", "Fixed now"],
  ["still_wrong", "Still not right"],
];
var OTHER_SETUP_SQL = "Run add-other-findings.sql in the Supabase SQL Editor (one time).";
function useOtherFindings(sessionId) {
  let [rows, setRows] = useState([]);
  let [ok, setOk] = useState(null); // null = loading, false = table missing
  let timers = useRef({});
  let pending = useRef({});
  let [saving, setSaving] = useState(false);
  useEffect(() => {
    if (!supabase || !sessionId) return;
    let live = true;
    supabase
      .from("other_findings")
      .select("*")
      .eq("session_id", sessionId)
      .order("created_at", { ascending: true })
      .then(({ data, error }) => {
        if (!live) return;
        if (error) {
          console.warn("Other findings unavailable (run add-other-findings.sql):", error.message);
          setOk(false);
          return;
        }
        setOk(true);
        setRows(data || []);
      });
    let ch = supabase
      .channel(`other-findings-${sessionId}`)
      .on("postgres_changes", { event: "*", schema: "public", table: "other_findings", filter: `session_id=eq.${sessionId}` }, (pl) => {
        setRows((rs) => {
          if (pl.eventType === "DELETE") return rs.filter((r) => r.id !== pl.old?.id);
          let n = pl.new;
          // Keep my own unsaved typing if a change of mine is still on its way.
          if (pending.current[n.id]) n = { ...n, ...pending.current[n.id] };
          let i = rs.findIndex((r) => r.id === n.id);
          if (i < 0) return [...rs, n].sort((a, b) => String(a.created_at).localeCompare(String(b.created_at)));
          let next = rs.slice();
          next[i] = { ...rs[i], ...n };
          return next;
        });
      })
      .subscribe();
    return () => {
      live = false;
      supabase.removeChannel(ch);
    };
  }, [sessionId]);
  let add = async (me) => {
    let { data, error } = await supabase.from("other_findings").insert({ session_id: sessionId, tester_name: me }).select().single();
    if (error) throw error;
    setRows((rs) => (rs.some((r) => r.id === data.id) ? rs : [...rs, data]));
    return data;
  };
  let update = (id, patch) => {
    setRows((rs) => rs.map((r) => (r.id === id ? { ...r, ...patch } : r)));
    pending.current[id] = { ...(pending.current[id] || {}), ...patch };
    setSaving(true);
    clearTimeout(timers.current[id]);
    timers.current[id] = setTimeout(async () => {
      let p = pending.current[id];
      delete pending.current[id];
      let { error } = await supabase.from("other_findings").update({ ...p, updated_at: new Date().toISOString() }).eq("id", id);
      if (error) console.error("Saving the finding failed:", error);
      if (!Object.keys(pending.current).length) setSaving(false);
    }, 600);
  };
  let remove = async (row) => {
    let paths = (row.screenshots || []).flatMap((z) => [z.path, z.annotated_path]).filter(Boolean);
    setRows((rs) => rs.filter((r) => r.id !== row.id));
    await supabase.from("other_findings").delete().eq("id", row.id);
    if (paths.length) supabase.storage.from("screenshots").remove(paths).catch(() => {});
  };
  return { rows, ok, add, update, remove, saving };
}
// Upload images for a finding; returns screenshot entries like the tests use ({ url, path, name }).
var uploadOtherShots = async (sessionId, rowId, files) => {
  let out = [];
  for (let f of files) {
    if (!/^image\//.test(f.type || "")) continue;
    if (f.size > 10 * 1024 * 1024) continue;
    let safe = String(f.name || "screenshot.png").replace(/[^\w.-]+/g, "-").slice(-60);
    let path = `${sessionId}/other/${rowId}/${Date.now()}-${safe}`;
    let { error } = await supabase.storage.from("screenshots").upload(path, f, { contentType: f.type || "image/png" });
    if (error) {
      console.error("Screenshot upload failed:", error);
      continue;
    }
    let {
      data: { publicUrl },
    } = supabase.storage.from("screenshots").getPublicUrl(path);
    out.push({ url: publicUrl, path, name: f.name || "screenshot.png", annotations: [] });
  }
  return out;
};
var otherDate = (t) => (t ? new Date(t).toLocaleDateString([], { day: "numeric", month: "short" }) : "");
var OTHER_STATUS_CLS = { in_progress: "text-wip-300", fixed: "text-sky-300", ready: "text-sky-200 font-medium" };
function OtherFindingsView({ other, sessionId, me, role, modules = [], phone = false }) {
  // role: "tester" (add / edit own rows), "dev" (reply + status), "view" (read-only, e.g. Test Overview)
  let [who, setWho] = useState("all");
  let [type, setType] = useState("");
  let [viewer, setViewer] = useState(null); // { rowId, kind, idx }
  let [confirmDel, setConfirmDel] = useState(null);
  let [busy, setBusy] = useState("");
  let [linkFor, setLinkFor] = useState(null);
  let [linkText, setLinkText] = useState("");
  let bottomRef = useRef(null);
  if (other.ok === null) return <div className="flex-1 flex items-center justify-center text-sm text-gray-500">Loading…</div>;
  if (other.ok === false)
    return (
      <div className="flex-1 flex items-center justify-center p-6">
        <div className="max-w-sm text-center text-sm text-gray-400">
          <div className="text-gray-100 font-semibold mb-1">Other findings needs a one-time setup</div>
          {OTHER_SETUP_SQL}
        </div>
      </div>
    );
  let rows = other.rows.filter((r) => (who === "mine" ? r.tester_name === me : true) && (!type || r.type === type));
  let mineEditable = (r) => role === "tester" && r.tester_name === me;
  let isDev = role === "dev";
  let addRow = async () => {
    setBusy("add");
    try {
      await other.add(me);
      setTimeout(() => bottomRef.current?.scrollIntoView({ block: "end", behavior: "smooth" }), 50);
    } catch (err) {
      alert(err.message || "Couldn’t add a finding.");
    }
    setBusy("");
  };
  let addShots = async (r, files) => {
    setBusy(r.id);
    let got = await uploadOtherShots(sessionId, r.id, Array.from(files || []));
    setBusy("");
    if (got.length) other.update(r.id, { screenshots: [...(r.screenshots || []), ...got] });
  };
  let addLink = (r) => {
    let v = linkText.trim();
    if (!v) return setLinkFor(null);
    if (!/^https?:\/\//i.test(v)) v = "https://" + v;
    other.update(r.id, { recordings: [...(r.recordings || []), { url: v }] });
    setLinkFor(null);
    setLinkText("");
  };
  let viewerRow = viewer && other.rows.find((x) => x.id === viewer.rowId);
  let inp = "w-full bg-gray-950 border border-gray-800 rounded-sm px-2 py-1.5 text-base sm:text-[13px] text-gray-100 placeholder-gray-500 focus:outline-none focus:border-gray-600 disabled:bg-transparent disabled:border-transparent disabled:px-0 disabled:text-gray-200";
  let sel = "w-full h-8 bg-gray-950 border border-gray-800 rounded-sm px-2 text-base sm:text-[13px] text-gray-100 focus:outline-none focus:border-gray-600";
  let text = (v) => <span className="whitespace-pre-wrap text-[13px] text-gray-200">{v ? normalizePath(v) : <span className="text-gray-600">—</span>}</span>;
  let cells = (r) => {
    let mine = mineEditable(r);
    let st = r.dev_status || "";
    return {
      date: <span className="text-xs text-gray-400 whitespace-nowrap">{otherDate(r.created_at)}</span>,
      who: <span className="text-[13px] text-gray-200 whitespace-nowrap">{r.tester_name}</span>,
      type: mine ? (
        <select className={sel} value={r.type || ""} onChange={(ev) => other.update(r.id, { type: ev.target.value })} aria-label="Type">
          <option value="">Pick a type</option>
          {OTHER_TYPES.map((t) => (
            <option key={t}>{t}</option>
          ))}
        </select>
      ) : (
        text(r.type)
      ),
      module: mine ? (
        <select className={sel} value={r.module || ""} onChange={(ev) => other.update(r.id, { module: ev.target.value })} aria-label="Module">
          <option value="">—</option>
          {Array.from(new Set([...modules, r.module].filter(Boolean))).map((m) => (
            <option key={m}>{m}</option>
          ))}
        </select>
      ) : (
        text(r.module)
      ),
      where: mine ? (
        <input className={inp} value={r.location || ""} placeholder="Which screen" onChange={(ev) => other.update(r.id, { location: ev.target.value })} aria-label="Where" />
      ) : (
        text(r.location)
      ),
      details: mine ? (
        <textarea
          className={`${inp} resize-y`}
          rows={2}
          value={r.details || ""}
          placeholder="What happened, and what you expected. Paste screenshots here too."
          onChange={(ev) => other.update(r.id, { details: prettyArrows(ev.target.value) })}
          onPaste={(ev) => {
            let files = Array.from(ev.clipboardData?.files || []).filter((f) => /^image\//.test(f.type));
            if (files.length) {
              ev.preventDefault();
              addShots(r, files);
            }
          }}
          aria-label="What happened"
        />
      ) : (
        text(r.details)
      ),
      evidence: (
        <div className="flex flex-wrap items-center gap-1.5">
          {(r.screenshots || []).map((z, i) => (
            <button key={z.path || i} onClick={() => setViewer({ rowId: r.id, kind: "shots", idx: i })} className="w-10 h-10 rounded-sm overflow-hidden border border-gray-700 bg-gray-950" title={`Fig. ${i + 1}`}>
              <img src={z.url} alt="" loading="lazy" className="w-full h-full object-cover" />
            </button>
          ))}
          {(r.recordings || []).map((z, i) => (
            <button key={i} onClick={() => setViewer({ rowId: r.id, kind: "recs", idx: i })} className="h-10 px-2 inline-flex items-center gap-1 rounded-sm border border-gray-700 text-[11px] text-gray-300 hover:border-gray-500">
              <Play className="w-3 h-3" /> Link {i + 1}
            </button>
          ))}
          {mine && (
            <Fragment>
              <label className={`h-10 px-2 inline-flex items-center gap-1 rounded-sm border border-dashed border-gray-700 text-[11px] text-gray-400 hover:text-gray-100 cursor-pointer ${busy === r.id ? "opacity-60" : ""}`}>
                <ImageIcon className="w-3.5 h-3.5" /> {busy === r.id ? "Uploading…" : "Image"}
                <input type="file" accept="image/*" multiple className="hidden" onChange={(ev) => addShots(r, ev.target.files)} />
              </label>
              {linkFor === r.id ? (
                <input
                  autoFocus
                  value={linkText}
                  onChange={(ev) => setLinkText(ev.target.value)}
                  onKeyDown={(ev) => {
                    if (ev.key === "Enter") addLink(r);
                    if (ev.key === "Escape") setLinkFor(null);
                  }}
                  onBlur={() => addLink(r)}
                  placeholder="Paste a Drive, Loom or YouTube link"
                  className={`${inp} w-56`}
                />
              ) : (
                <button onClick={() => setLinkFor(r.id)} className="h-10 px-2 inline-flex items-center gap-1 rounded-sm border border-dashed border-gray-700 text-[11px] text-gray-400 hover:text-gray-100">
                  <Link className="w-3.5 h-3.5" /> Link
                </button>
              )}
            </Fragment>
          )}
          {!mine && !(r.screenshots || []).length && !(r.recordings || []).length && <span className="text-gray-600">—</span>}
        </div>
      ),
      reply: isDev ? (
        <textarea className={`${inp} resize-y`} rows={2} value={r.dev_reply || ""} placeholder="Reply to the tester" onChange={(ev) => other.update(r.id, { dev_reply: ev.target.value, dev_by: me })} aria-label="Developer reply" />
      ) : (
        <div>
          {text(r.dev_reply)}
          {r.dev_reply && r.dev_by && <div className="text-[11px] text-gray-500">{r.dev_by}</div>}
        </div>
      ),
      status: isDev ? (
        <select className={sel} value={st} onChange={(ev) => other.update(r.id, { dev_status: ev.target.value || null, dev_by: me })} aria-label="Status">
          {OTHER_STATUS.map(([k, l]) => (
            <option key={k} value={k}>
              {l}
            </option>
          ))}
        </select>
      ) : (
        <span className={`text-[13px] whitespace-nowrap ${OTHER_STATUS_CLS[st] || "text-gray-600"}`}>{(OTHER_STATUS.find(([k]) => k === st) || OTHER_STATUS[0])[1]}</span>
      ),
      retest:
        mine && (st === "ready" || r.retest) ? (
          <select className={sel} value={r.retest || ""} onChange={(ev) => other.update(r.id, { retest: ev.target.value || null })} aria-label="Re-tested">
            {OTHER_RETEST.map(([k, l]) => (
              <option key={k} value={k}>
                {l}
              </option>
            ))}
          </select>
        ) : (
          <span className={`text-[13px] whitespace-nowrap ${r.retest === "fixed_now" ? "text-green-400" : r.retest === "still_wrong" ? "text-red-400" : "text-gray-600"}`}>
            {(OTHER_RETEST.find(([k]) => k === (r.retest || "")) || OTHER_RETEST[0])[1]}
          </span>
        ),
      del: mine ? (
        <button onClick={() => setConfirmDel(r)} className="p-1.5 text-gray-500 hover:text-red-300" aria-label="Delete this finding" title="Delete this finding">
          <Trash2 className="w-4 h-4" />
        </button>
      ) : null,
    };
  };
  let header = (
    <div className="flex-shrink-0 px-4 sm:px-6 pt-4 pb-3 border-b border-gray-800 bg-gray-900">
      <div className="flex items-start gap-3 flex-wrap">
        <div className="flex-1 min-w-0">
          <h2 className="text-lg font-semibold text-gray-100">Other findings</h2>
          <div className="text-xs text-gray-500">
            Anything the tests didn’t cover: something you can’t find, something confusing, a bug outside the steps, or an idea.
            {role !== "view" && <span className="ml-2 inline-flex align-middle"><SaveIndicator saving={other.saving} /></span>}
          </div>
        </div>
      </div>
      <div className="mt-3 flex items-center gap-2 flex-wrap">
        <div className="flex bg-gray-800 p-0.5 rounded-sm text-xs" role="group" aria-label="Whose findings">
          {[
            ["all", `Everyone ${other.rows.length}`],
            ["mine", `Just mine ${other.rows.filter((r) => r.tester_name === me).length}`],
          ].map(([k, l]) =>
            role === "view" && k === "mine" ? null : (
              <button key={k} onClick={() => setWho(k)} aria-pressed={who === k} className={`px-3 h-7 rounded-sm ${who === k ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}>
                {l}
              </button>
            ),
          )}
        </div>
        <select value={type} onChange={(ev) => setType(ev.target.value)} className="h-8 px-2 bg-gray-950 border border-gray-800 rounded-sm text-base sm:text-xs text-gray-300" aria-label="Type">
          <option value="">All types</option>
          {OTHER_TYPES.map((t) => (
            <option key={t}>{t}</option>
          ))}
        </select>
      </div>
    </div>
  );
  let addBtn =
    role === "tester" ? (
      <button
        onClick={addRow}
        disabled={busy === "add"}
        className="inline-flex items-center gap-1.5 h-9 px-3 rounded-sm border border-dashed border-gray-700 text-sm text-gray-300 hover:text-gray-100 hover:border-gray-500 disabled:opacity-60"
      >
        <Plus className="w-4 h-4" /> {busy === "add" ? "Adding…" : "Add a finding"}
      </button>
    ) : null;
  let cols = [
    ["#", 44],
    ["Date", 76],
    ["Who", 120],
    ["Type", 210],
    ["Module", 150],
    ["Where (which screen)", 190],
    ["What happened / what you expected", 340],
    ["Screenshots and links", 230],
    ["Developer reply", 280],
    ["Status", 150],
    ["Re-tested", 150],
    ["", 48],
  ];
  let tableW = cols.reduce((a2, c2) => a2 + c2[1], 0);
  let keys = ["date", "who", "type", "module", "where", "details", "evidence", "reply", "status", "retest", "del"];
  return (
    <div className="flex-1 min-h-0 flex flex-col bg-gray-950">
      {header}
      <div className="flex-1 min-h-0 overflow-auto">
        {rows.length === 0 && (
          <div className="px-6 py-10 text-center text-sm text-gray-500">
            {other.rows.length ? "No findings match the filters." : role === "tester" ? "Nothing here yet. Add the first finding." : "No other findings yet."}
          </div>
        )}
        {phone ? (
          <div className="p-3 space-y-3">
            {rows.map((r, n) => {
              let c = cells(r);
              let f = (label, el) => (
                <div>
                  <div className="text-[11px] text-gray-500 mb-0.5">{label}</div>
                  {el}
                </div>
              );
              return (
                <div key={r.id} className="border border-gray-800 rounded-sm bg-gray-900 p-3 space-y-2.5">
                  <div className="flex items-center gap-2 text-xs text-gray-400">
                    <span className="font-mono">#{other.rows.indexOf(r) + 1}</span>
                    {c.who}
                    <span>· {otherDate(r.created_at)}</span>
                    <span className="flex-1" />
                    {c.del}
                  </div>
                  {f("Type", c.type)}
                  {f("Module", c.module)}
                  {f("Where (which screen)", c.where)}
                  {f("What happened / what you expected", c.details)}
                  {f("Screenshots and links", c.evidence)}
                  {f("Developer reply", c.reply)}
                  <div className="grid grid-cols-2 gap-2">
                    {f("Status", c.status)}
                    {f("Re-tested", c.retest)}
                  </div>
                </div>
              );
            })}
          </div>
        ) : (
          rows.length > 0 && (
            <table className="border-separate border-spacing-0 table-fixed" style={{ width: tableW }}>
              <colgroup>
                {cols.map(([, w], i) => (
                  <col key={i} style={{ width: w }} />
                ))}
              </colgroup>
              <thead className="sticky top-0 z-10">
                <tr>
                  {cols.map(([l], i) => (
                    <th key={i} className="px-3 py-2 text-left text-xs font-medium text-gray-400 whitespace-nowrap bg-gray-900 border-b border-r border-gray-800">
                      {l}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {rows.map((r) => {
                  let c = cells(r);
                  return (
                    <tr key={r.id} className="align-top">
                      <td className="px-3 py-2 border-b border-r border-gray-800 font-mono text-[11px] text-gray-500">{other.rows.indexOf(r) + 1}</td>
                      {keys.map((k) => (
                        <td key={k} className="px-3 py-2 border-b border-r border-gray-800">
                          {c[k]}
                        </td>
                      ))}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )
        )}
        {addBtn && (
          <div ref={bottomRef} className="px-4 sm:px-6 py-3">
            {addBtn}
          </div>
        )}
      </div>
      {viewer && viewerRow && viewer.kind === "shots" && (
        <ScreenshotLightbox
          screenshots={viewerRow.screenshots || []}
          startIdx={viewer.idx}
          onClose={() => setViewer(null)}
          editable={mineEditable(viewerRow)}
          onAnnotationsChange={(i, ann) =>
            other.update(viewerRow.id, { screenshots: (viewerRow.screenshots || []).map((z, k) => (k === i ? { ...z, annotations: ann } : z)) })
          }
        />
      )}
      {viewer && viewerRow && viewer.kind === "recs" && <RecordingPlayer recordings={viewerRow.recordings || []} startIdx={viewer.idx} onClose={() => setViewer(null)} />}
      {confirmDel && (
        <ConfirmDialog
          title="Delete this finding?"
          message="The finding, its screenshots and any developer reply are removed for everyone."
          confirmLabel="Delete"
          danger={true}
          onConfirm={() => {
            other.remove(confirmDel);
            setConfirmDel(null);
          }}
          onCancel={() => setConfirmDel(null)}
        />
      )}
    </div>
  );
}
function TesterTabBar({ names, active, onSelect, me, stats, lockOthers = false, overviewUrl = undefined, extra = null }) {
  let refs = useRef({});
  useEffect(() => {
    let el = refs.current[active];
    if (el && el.scrollIntoView) el.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [active]);
  let onKeyDown = (ev) => {
    if (ev.key !== "ArrowLeft" && ev.key !== "ArrowRight") return;
    let i = names.indexOf(active);
    let next = names[(i + (ev.key === "ArrowRight" ? 1 : names.length - 1)) % names.length];
    if (next) {
      ev.preventDefault();
      onSelect(next);
      refs.current[next]?.focus();
    }
  };
  if (names.length === 0) return null;
  // Same height as the side panel’s bottom bar (45px incl. its top border) so the two line up.
  return (
    <div className="flex-shrink-0 h-[45px] flex items-stretch bg-gray-900 border-t border-gray-800 select-none text-[13px]">
      <div
        className="flex items-center gap-1.5 px-3 text-gray-500 border-r border-gray-800 flex-shrink-0"
        title="Each tester has their own results for every test"
      >
        <Users className="w-4 h-4" />
        <span className="hidden sm:inline">Testers</span>
      </div>
      <div role="tablist" aria-label="Testers" onKeyDown={onKeyDown} className="flex-1 min-w-0 flex items-stretch overflow-x-auto">
        {names.map((n) => {
          let on = n === active && !extra?.active;
          let st = stats[n] || { done: 0, total: 0, issues: 0 };
          let isMe = me && n === me;
          let ro = lockOthers && !isMe;
          return (
            <button
              key={n}
              ref={(el) => (refs.current[n] = el)}
              role="tab"
              aria-selected={on}
              tabIndex={on ? 0 : -1}
              onClick={() => onSelect(n)}
              title={`${n}${isMe ? " (you)" : ""}: ${st.done} of ${st.total} tested${st.issues ? `, ${st.issues} with issues` : ""}${ro ? ". Read-only" : ""}`}
              className={`relative flex items-center gap-1.5 px-3.5 -mt-px whitespace-nowrap border-r border-gray-800 border-t-2 transition-colors focus:outline-none focus-visible:bg-gray-800 ${
                on ? "bg-gray-950 text-gray-100 border-t-gray-100 font-medium" : "border-t-transparent text-gray-400 hover:text-gray-200 hover:bg-gray-800/60"
              }`}
            >
              <span>{n}</span>
              {isMe && <span className="text-gray-500 font-normal">(you)</span>}
              <span className={`tabular-nums text-xs font-normal ${on ? "text-gray-300" : "text-gray-400"}`}>
                {st.done}/{st.total}
              </span>
              {st.issues > 0 && (
                <span
                  className="min-w-[18px] h-[18px] px-1 rounded-sm bg-red-500 text-white text-[11px] font-bold tabular-nums flex items-center justify-center"
                  title={`${st.issues} failed, blocked or needs review`}
                  aria-label={`${st.issues} with issues`}
                >
                  {st.issues}
                </span>
              )}
              {ro && <Lock className="w-3.5 h-3.5 text-gray-500" />}
            </button>
          );
        })}
      </div>
      {/* Fixed last tab: Other findings (not tied to a test). */}
      {extra && (
        <button
          onClick={extra.onClick}
          aria-pressed={extra.active}
          className={`relative flex-shrink-0 flex items-center gap-1.5 px-3.5 -mt-px whitespace-nowrap border-l border-gray-800 border-t-2 transition-colors ${
            extra.active ? "bg-gray-950 text-gray-100 border-t-gray-100 font-medium" : "border-t-transparent text-gray-400 hover:text-gray-200 hover:bg-gray-800/60"
          }`}
          title="Findings that aren’t tied to a test"
        >
          <span>Other findings</span>
          {extra.count > 0 && <span className="tabular-nums text-xs font-normal text-gray-400">{extra.count}</span>}
        </button>
      )}
    </div>
  );
}
var getTesterStatus = (e) => TESTER_STATUSES.find((t) => t.value === e) || TESTER_STATUSES[0];
function TesterPortal({ session: e, myName: t, onLogout: a }) {
  let discussionUnread = useDiscussionUnread(e?.id, t, "tester");
  let profileEmojis = useProfileEmojis(e?.id);
  let [r, o] = useState([]);
  // All testers' findings, grouped by tester. Edits only ever go to my own slot (t).
  let [allF, setAllF] = useState({});
  let [viewTab, setViewTab] = useState(t);
  let [schemaOld, setSchemaOld] = useState(false);
  let readOnly = viewTab !== t;
  let mine = allF[t] || {};
  let s = allF[viewTab] || {};
  let l = (upd) =>
    setAllF((prev) => ({ ...prev, [t]: typeof upd === "function" ? upd(prev[t] || {}) : upd }));
  let [i, u] = useState({});
  let [d, c] = useState(true);
  let [p, h] = useState("");
  let [b, _, S, I] = useBaseUrlState(e.id, e.base_url);
  let [x, g] = useState(null);
  let [v, k] = useState("");
  let [C, m] = useState(false);
  let [f, w] = useState("All");
  // Everyone runs every test now, so the CSV's tester assignment is an optional "Suggested" filter.
  // List scope: "mine" = the viewed tester's own set (Suggested), "all" = every test. Starts on Suggested, so each
  // tester tab shows that tester's tests; sessions without assignments look the same either way.
  let [T, A] = useState("mine");
  let [j, M] = useState((() => !(typeof window !== "undefined" && window.innerWidth < MOBILE_BREAKPOINT)));
  let [listGrouped, setListGrouped] = useListGrouped();
  let devStepNotes = useDevStepNotes(e.id);
  let isNarrow = useIsMobile(MOBILE_BREAKPOINT);
  let isPhone = useIsMobile(640);
  let chat = useChatLayout(isPhone);
  let barHidden = useHideOnScroll(isPhone);
  // Phone layout: sheets for whose results / More, and panels opened from the More sheet.
  let [phoneTesterOpen, setPhoneTesterOpen] = useState(false);
  let [phoneMoreOpen, setPhoneMoreOpen] = useState(false);
  let [phoneRequest, setPhoneRequest] = useState(null);
  let [optionsSignal, setOptionsSignal] = useState(0);
  // Other findings: the fixed last tab in the tester tabs row; shown in place of the test details.
  let other = useOtherFindings(e.id);
  let [otherOpen, setOtherOpen] = useState(false);
  let popups = useDiscussionPopups({ sessionId: e?.id, testCases: r, currentTestId: x, chatVisible: chat.visible && !otherOpen });
  let sessionModules = Array.from(new Set(r.map((x) => String(x.module || "").trim()).filter(Boolean)));
  // Desktop: path chip clicks also open the page in the preview panel (in place of the test list).
  let [previewUrl, setPreviewUrl] = useState(null);
  let previewOn = e.preview_enabled === true;
  useEffect(() => {
    if (isNarrow || !previewOn) {
      setPreviewUrl(null);
      return;
    }
    let h = (ev) => ev.detail?.url && setPreviewUrl(ev.detail.url);
    window.addEventListener("uat-preview", h);
    return () => window.removeEventListener("uat-preview", h);
  }, [isNarrow, previewOn]);
  let [attn, setAttn] = useState({ unread: 0, readme: false, files: false, hasReadme: false, hasFiles: false });
  usePortalTabTitle(e, "Tester");
  let linkPending = useOpenLinkedTest(r, testerTabNames(e.testers, allF), g, setViewTab, { sessionId: e.id, role: "tester", selectedId: x, tab: viewTab });
  useSearchShortcut(() => M(true), () => m(true), () => {
    k("");
    m(false);
  });
  let [W, V] = useState(null);
  let [F, se] = useState(false);
  let [filterPriority, setFilterPriority] = useState("All");
  let [filterFocusArea, setFilterFocusArea] = useState("All");
  let E = `uat-pro-tester-focus-${e.id}-${t}`;
  useEffect(() => {
    try {
      let N = localStorage.getItem(E);
      if (N) {
        let G = JSON.parse(N);
        if (Array.isArray(G) && G.length > 0) {
          V(new Set(G));
        }
      }
    } catch {}
  }, [E]);
  useEffect(() => {
    try {
      if (W && W.size > 0) {
        localStorage.setItem(E, JSON.stringify([...W]));
      } else {
        localStorage.removeItem(E);
      }
    } catch {}
  }, [W, E]);
  let D = useRef(new Set());
  let O = useRef({});
  let B = useRef(mine);
  B.current = mine;
  let [ne, he] = useState(() => new Set());
  let [ie, ue] = useState(() => new Set());
  let [pe, me] = useState({});
  let Y = (N) =>
    me((G) => {
      if (!G[N]) {
        return G;
      }
      let Q = {
        ...G,
      };
      delete Q[N];
      return Q;
    });
  useEffect(() => {
    let N = false;
    (async () => {
      c(true);
      let [G, Q, z, ok] = await Promise.all([
        supabase.from("test_cases").select("*").eq("session_id", e.id).order("position"),
        supabase.from("findings").select("*").eq("session_id", e.id),
        supabase.from("done_marks").select("*").eq("session_id", e.id),
        findingsSchemaReady(),
      ]);
      if (N) {
        return;
      }
      if (!ok) {
        setSchemaOld(true);
        c(false);
        return;
      }
      if (G.error || Q.error || z.error) {
        h((G.error || Q.error || z.error).message);
        c(false);
        return;
      }
      o((G.data || []).filter((Le) => !Le.removed_at));
      setAllF(groupFindingsByTester(Q.data));
      let ce = {};
      (z.data || []).forEach((Le) => {
        ce[Le.test_case_id] ||= [];
        ce[Le.test_case_id].push({
          developer_name: Le.developer_name,
          done_at: Le.done_at,
          status: Le.status || "fixed",
          note: Le.note || "",
          fix_stage: Le.fix_stage || null,
        });
      });
      u(ce);
      c(false);
      if ((G.data || []).length > 0) {
        g(G.data[0].id);
      }
    })();
    return () => {
      N = true;
    };
  }, [e.id]);
  useEffect(() => {
    let N = supabase
      .channel(`findings-${e.id}`)
      .on(
        "postgres_changes",
        {
          event: "*",
          schema: "public",
          table: "findings",
          filter: `session_id=eq.${e.id}`,
        },
        (G) => {
          // Ignore echoes of my own edits that are still waiting to save.
          setAllF((prev) =>
            applyFindingEvent(prev, G, (row) => row.tester_name === t && D.current.has(row.test_case_id)),
          );
        },
      )
      .subscribe();
    return () => {
      supabase.removeChannel(N);
    };
  }, [e.id]);
  useEffect(() => {
    let N = supabase
      .channel(`tester-done-${e.id}`)
      .on(
        "postgres_changes",
        {
          event: "*",
          schema: "public",
          table: "done_marks",
          filter: `session_id=eq.${e.id}`,
        },
        (G) => {
          if (G.eventType === "INSERT" || G.eventType === "UPDATE") {
            let Q = G.new;
            u((z) => {
              let re = (z[Q.test_case_id] || []).filter((ce) => ce.developer_name !== Q.developer_name);
              return {
                ...z,
                [Q.test_case_id]: [
                  ...re,
                  {
                    developer_name: Q.developer_name,
                    done_at: Q.done_at,
                    status: Q.status || "fixed",
                    note: Q.note || "",
                    fix_stage: Q.fix_stage || null,
                  },
                ],
              };
            });
          } else if (G.eventType === "DELETE") {
            let Q = G.old;
            u((z) => {
              let re = z[Q.test_case_id] || [];
              return {
                ...z,
                [Q.test_case_id]: re.filter((ce) => ce.developer_name !== Q.developer_name),
              };
            });
          }
        },
      )
      .subscribe();
    return () => {
      supabase.removeChannel(N);
    };
  }, [e.id]);
  let fe = (N, G) => {
    // Other testers' tabs are read-only.
    if (readOnly) {
      return;
    }
    if (r.find((z) => z.id === N)) {
      // Ping anyone newly @mentioned in a note.
      let before = findingNoteFields(s[N]);
      let after = findingNoteFields({ ...(s[N] || {}), ...G });
      Object.keys(after).forEach((k) => {
        if (after[k] !== (before[k] || "") && after[k].includes("@")) {
          sendPings({ sessionId: e.id, testCaseId: N, from: t, fromRole: "tester", testerTab: t, field: noteFieldLabel(k), oldText: before[k] || "", newText: after[k], names: sessionPeople(e) });
        }
      });
      l((z) => {
        let ce = {
          ...(z[N] || {
            test_case_id: N,
            session_id: e.id,
            tester_name: t,
            status: "Not Tested",
            tested_by: t,
            notes: "",
            other_observations: "",
            bug_severity: "",
            step_checks: {},
            step_notes: {},
            recordings: [],
          }),
          ...G,
        };
        ce.tested_by ||= t;
        ce.updated_by = t;
        ce.updated_at = new Date().toISOString();
        return {
          ...z,
          [N]: ce,
        };
      });
      if (
        G.status &&
        REGRESSION_STATUSES.includes(G.status) &&
        (i[N] || []).filter((re) => isRetestReady(re)).length > 0
      ) {
        // Failing again clears "retest ready" fixes; "not merged" ones stay, since that fix isn't live yet.
        let clearDevs = (i[N] || []).filter((re) => isRetestReady(re)).map((re) => re.developer_name);
        u((re) => {
          let ce = (re[N] || []).filter((We) => !isRetestReady(We));
          let Le = {
            ...re,
          };
          if (ce.length > 0) {
            Le[N] = ce;
          } else {
            delete Le[N];
          }
          return Le;
        });
        (async () => {
          let { error: re } = await supabase
            .from("done_marks")
            .delete()
            .eq("test_case_id", N)
            .eq("status", "fixed")
            .in("developer_name", clearDevs);
          if (re) {
            console.error("Failed to clear fixed marks after rejection:", re);
          }
        })();
      }
      D.current.add(N);
      he((z) => {
        if (z.has(N)) {
          return z;
        }
        let re = new Set(z);
        re.add(N);
        return re;
      });
      clearTimeout(O.current[N]);
      O.current[N] = setTimeout(async () => {
        let z = B.current[N];
        if (!z) {
          return;
        }
        let re = {
          test_case_id: N,
          session_id: e.id,
          tester_name: t,
          status: z.status || "Not Tested",
          tested_by: z.tested_by || t,
          notes: z.notes || "",
          other_observations: z.other_observations || "",
          bug_severity: z.bug_severity || "",
          step_checks: z.step_checks || {},
          step_notes: z.step_notes || {},
          recordings: z.recordings || [],
          screenshots: z.screenshots || [],
          updated_by: t,
          updated_at: new Date().toISOString(),
        };
        let { error: ce } = await supabase.from("findings").upsert(re, {
          onConflict: "test_case_id,tester_name",
        });
        D.current.delete(N);
        he((Le) => {
          if (!Le.has(N)) {
            return Le;
          }
          let We = new Set(Le);
          We.delete(N);
          return We;
        });
        if (ce) {
          console.error("Save failed:", ce);
        }
      }, 600);
    }
  };
  let Ce = async (N, G) => {
    if (readOnly) {
      return;
    }
    let Q = Array.from(G).filter((q) => q.type && q.type.startsWith("image/"));
    if (Q.length === 0) {
      return;
    }
    let z = Q.filter((q) => q.size > MAX_UPLOAD_BYTES);
    let re = Q.filter((q) => q.size <= MAX_UPLOAD_BYTES);
    if (z.length > 0) {
      let q = z.map(
        (oe) =>
          `${oe.name || "screenshot"} (${(oe.size / 1024 / 1024).toFixed(1)} MB) \u2014 over the ${MAX_UPLOAD_BYTES / 1024 / 1024} MB limit`,
      );
      me((oe) => ({
        ...oe,
        [N]: q,
      }));
      setTimeout(() => Y(N), 8000);
    }
    if (re.length === 0) {
      return;
    }
    ue((q) => {
      if (q.has(N)) {
        return q;
      }
      let oe = new Set(q);
      oe.add(N);
      return oe;
    });
    let ce = await Promise.all(
      re.map(async (q) => {
        let oe = (q.name || "screenshot").replace(/[^a-zA-Z0-9._-]/g, "_").slice(0, 80);
        let $t = `${e.id}/${N}/${crypto.randomUUID()}-${oe}`;
        let { error: Qe } = await supabase.storage.from("screenshots").upload($t, q, {
          contentType: q.type,
          upsert: false,
        });
        if (Qe) {
          console.error("Screenshot upload failed:", Qe);
          return {
            failed: true,
            msg: `${q.name || "screenshot"} \u2014 ${Qe.message || "upload failed"}`,
          };
        }
        let {
          data: { publicUrl: ya },
        } = supabase.storage.from("screenshots").getPublicUrl($t);
        return {
          path: $t,
          url: ya,
          name: q.name || "screenshot",
          size: q.size || 0,
          uploaded_by: t,
          uploaded_at: new Date().toISOString(),
        };
      }),
    );
    let Le = ce.filter((q) => q && q.failed).map((q) => q.msg);
    let We = ce.filter((q) => q && !q.failed);
    ue((q) => {
      if (!q.has(N)) {
        return q;
      }
      let oe = new Set(q);
      oe.delete(N);
      return oe;
    });
    if (Le.length > 0) {
      me((q) => ({
        ...q,
        [N]: [...(q[N] || []), ...Le],
      }));
      setTimeout(() => Y(N), 8000);
    }
    if (We.length === 0) {
      return;
    }
    let St = B.current[N]?.screenshots || [];
    fe(N, {
      screenshots: [...St, ...We],
    });
  };
  let be = async (N, G) => {
    if (readOnly) {
      return;
    }
    let Q = B.current[N]?.screenshots || [];
    let z = Q[G];
    let fnd = B.current[N] || {};
    let sn = {};
    Object.entries(fnd.step_notes || {}).forEach(([re, ce]) => {
      sn[re] = renumberFigRefs(ce, G + 1);
    });
    if (
      z &&
      (fe(N, {
        screenshots: Q.filter((re, ce) => ce !== G),
        notes: renumberFigRefs(fnd.notes, G + 1),
        other_observations: renumberFigRefs(fnd.other_observations, G + 1),
        step_notes: sn,
      }),
      z.path)
    ) {
      let { error: re } = await supabase.storage.from("screenshots").remove([z.path, z.annotated_path].filter(Boolean));
      if (re) {
        console.error("Screenshot storage delete failed:", re);
      }
    }
  };
  let xe = useRef(x);
  useEffect(() => {
    xe.current = x;
  }, [x]);
  let $ = useRef(Ce);
  $.current = Ce;
  useEffect(() => {
    let N = (G) => {
      let Q = xe.current;
      if (!Q) {
        return;
      }
      let z = G.clipboardData?.items;
      if (!z) {
        return;
      }
      let re = [];
      for (let ce of z) {
        if (ce.type && ce.type.startsWith("image/")) {
          let Le = ce.getAsFile();
          if (Le) {
            re.push(Le);
          }
        }
      }
      if (re.length > 0) {
        G.preventDefault();
        $.current(Q, re);
      }
    };
    window.addEventListener("paste", N);
    return () => window.removeEventListener("paste", N);
  }, []);
  let H = r.filter((N) => {
    if ((W && !W.has(N.id)) || (T === "mine" && N.initial_tester && N.initial_tester !== viewTab)) {
      return false;
    }
    let Q = s[N.id]?.status || "Not Tested";
    if (f !== "All" && f !== "__retest" && Q !== f) {
      return false;
    }
    if (filterPriority !== "All" && (N.priority || "") !== filterPriority) {
      return false;
    }
    if (filterFocusArea !== "All" && (N.focus || "") !== filterFocusArea) {
      return false;
    }
    if (!v) {
      return true;
    }
    let z = v.toLowerCase();
    return (
      (N.test_id || "").toLowerCase().includes(z) ||
      (N.title || "").toLowerCase().includes(z) ||
      (N.module || "").toLowerCase().includes(z) ||
      (N.feature || "").toLowerCase().includes(z) ||
      (N.focus || "").toLowerCase().includes(z) ||
      (N.priority || "").toLowerCase().includes(z)
    );
  });
  let K = new Set();
  let fixPending = new Set();
  let te = {};
  r.forEach((N) => {
    let G = i[N.id] || [];
    let Q = G.filter((re) => isRetestReady(re));
    if (G.some((re) => isNotMerged(re))) {
      fixPending.add(N.id);
    }
    if (Q.length > 0) {
      let re = Math.max(...Q.map((We) => new Date(We.done_at).getTime()));
      let ce = s[N.id];
      let Le = ce?.updated_at ? new Date(ce.updated_at).getTime() : 0;
      if (re > Le) {
        K.add(N.id);
      }
    }
    let z = G.filter((re) => re.status === "in_progress").map((re) => re.developer_name);
    if (z.length > 0) {
      te[N.id] = z;
    }
  });
  let P = r.find((N) => N.id === x);
  // "Ready to retest" filter, and the list follows the side panel's module groups.
  if (f === "__retest") H = H.filter((N) => K.has(N.id));
  if (listGrouped && !sameModuleForAll(r)) H = sortByModuleGroups(H);
  useSidebarArrowNav(H, x, g);
  useEffect(() => setOtherOpen(false), [x]);
  // Switching to another tester's tab (with Suggested on): open the first test of their set.
  let prevViewTab = useRef(viewTab);
  useEffect(() => {
    if (prevViewTab.current === viewTab) return;
    prevViewTab.current = viewTab;
    if (linkPending.current) return;
    if (T === "mine" && H.length) g(H[0].id);
  }, [viewTab]);
  // Switching to another tester's tab: their list loads with its first test already open.
  let firstTabRun = useRef(true);
  useEffect(() => {
    if (firstTabRun.current) {
      firstTabRun.current = false;
      return;
    }
    if (linkPending.current) {
      g(linkPending.current);
      linkPending.current = null;
      return;
    }
    if (H.length) g(H[0].id);
  }, [viewTab]);
  let X = P ? s[P.id] : null;
  let ve = r.filter((N) => {
    let G = s[N.id]?.status;
    return G && G !== "Not Tested";
  }).length;
  if (d) {
    return <Notice>Loading test cases…</Notice>;
  }
  if (schemaOld) {
    return <Notice variant="error">{SCHEMA_UPDATE_MESSAGE}</Notice>;
  }
  if (p) {
    return <Notice variant="error">Could not load session: {p}</Notice>;
  }
  // My own tab comes first.
  let tabNames = [t, ...testerTabNames(e.testers, allF).filter((n) => n !== t)];
  let tabStats = testerTabStats(tabNames, allF, r);
  // Reset clears my own tab only.
  let de = async () => {
    let N = r.map((Q) => Q.id);
    if (N.length === 0) {
      return;
    }
    let G = [];
    for (let Q of N) {
      let z = mine[Q];
      if (Array.isArray(z?.screenshots)) {
        for (let re of z.screenshots) {
          if (re?.path) {
            G.push(re.path);
            if (re.annotated_path) G.push(re.annotated_path);
          }
        }
      }
    }
    try {
      let { error: Q } = await supabase.from("findings").delete().eq("session_id", e.id).eq("tester_name", t);
      if (Q) {
        throw Q;
      }
      if (G.length > 0) {
        try {
          await supabase.storage.from("screenshots").remove(G);
        } catch (z) {
          console.warn("Some screenshot files could not be removed:", z);
        }
      }
      l({});
    } catch (Q) {
      console.error("Reset failed:", Q);
      alert("Could not reset your inputs. Check your connection and try again.");
    }
  };
  return (
    <BaseUrlContext.Provider value={b}>
    <PeopleContext.Provider value={{ names: sessionPeople(e), me: t }}>
    <ProfileEmojiContext.Provider value={profileEmojis}>
    <TestLinkContext.Provider value={(tc) => testLinkUrl(e.id, linkIdOf(tc), viewTab)}>
    <TestNavContext.Provider value={!j && !isPhone ? (() => { let ni = H.findIndex((z) => z.id === x); return { onShowList: () => M(true), pos: ni >= 0 ? ni + 1 : "–", total: H.length, onPrev: ni > 0 ? () => g(H[ni - 1].id) : null, onNext: ni >= 0 && ni < H.length - 1 ? () => g(H[ni + 1].id) : ni < 0 && H.length ? () => g(H[0].id) : null }; })() : null}>
      <div className="app-vh flex flex-col bg-gray-950 overflow-hidden text-gray-100 sm:pr-11">
      <div className="flex-1 min-h-0 flex">
        {previewUrl && <PreviewPanel url={previewUrl} onClose={() => setPreviewUrl(null)} onNavigate={setPreviewUrl} />}
        <div className={previewUrl ? "hidden" : "contents"}>
        <TesterSidebar
          unread={discussionUnread.unread}
          optionsSignal={optionsSignal}
          listGrouped={listGrouped}
          setListGrouped={setListGrouped}
          open={j}
          onClose={() => M(false)}
          sessionName={e.name}
          myName={t}
          viewName={viewTab}
          onLogout={a}
          onReset={de}
          testCases={r}
          findings={s}
          completed={ve}
          visibleCases={H}
          reviewFixIds={K}
          fixPendingIds={fixPending}
          wipByTest={te}
          selectedId={x}
          onSelect={(id) => {
            setOtherOpen(false);
            g(id);
          }}
          search={v}
          setSearch={k}
          searchOpen={C}
          setSearchOpen={m}
          filterStatus={f}
          setFilterStatus={w}
          filterPriority={filterPriority}
          setFilterPriority={setFilterPriority}
          filterFocusArea={filterFocusArea}
          setFilterFocusArea={setFilterFocusArea}
          scope={T}
          setScope={A}
          focusedIds={W}
          onClearFocus={() => V(null)}
          onOpenFocusModal={() => se(true)}
          baseUrl={b}
          setBaseUrl={_}
          hasBaseUrlOverride={S}
          resetBaseUrl={I}
        />
        </div>
        <div className="flex-1 min-w-0 flex flex-col relative" >
          {isPhone && (() => {
            let idx = H.findIndex((z) => z.id === x);
            let cur = idx >= 0 ? H[idx] : null;
            return (
              <PhoneTopBar
                testId={cur ? cur.test_id : "—"}
                pos={idx >= 0 ? idx + 1 : "–"}
                total={H.length}
                viewing={viewTab ? `${viewTab}${viewTab === t ? " (you)" : ""}` : ""}
                onList={() => M(true)}
                onJump={() => {
                  M(true);
                  m(true);
                }}
                onPrev={idx > 0 ? () => g(H[idx - 1].id) : null}
                onNext={idx >= 0 && idx < H.length - 1 ? () => g(H[idx + 1].id) : idx < 0 && H.length ? () => g(H[0].id) : null}
                onPickTester={() => setPhoneTesterOpen(true)}
                onMore={() => setPhoneMoreOpen(true)}
                moreDot={attn.unread > 0 || attn.readme || attn.files || (P ? (discussionUnread.unread[P.id] || 0) > 0 : false)}
              />
            );
          })()}
          {/* The "Show test list" button sits at the left end of the floating Pings / Read me row. */}
          {!j && !isPhone && (otherOpen || !P) && (
            <button
              onClick={() => M(true)}
              className="fixed bottom-14 left-4 z-30 w-9 h-[34px] flex items-center justify-center bg-gray-900 border border-gray-700 rounded-sm shadow-lg text-gray-400 hover:text-gray-100 transition-transform duration-200 ease-out"
              style={{ transform: barHidden ? "translateY(46px)" : undefined }}
              title="Show test list"
            >
              <PanelLeftOpen className="w-4 h-4" />
            </button>
          )}
          {otherOpen ? (
            <OtherFindingsView other={other} sessionId={e.id} me={t} role="tester" modules={sessionModules} phone={isPhone} />
          ) : P ? (
            <TesterTestDetail
              phone={isPhone}
              testCase={P}
              finding={X}
              readOnly={readOnly}
              viewName={viewTab}
              onBackToMine={() => setViewTab(t)}
              devMarks={i[P.id] || []}
              devStepNotes={devStepNotes.forTester(P.id, viewTab)}
              isSaving={!readOnly && ne.has(P.id)}
              isUploading={ie.has(P.id)}
              screenshotErrors={pe[P.id] || null}
              onChange={(N) => fe(P.id, N)}
              onAddScreenshots={(N) => Ce(P.id, N)}
              onRemoveScreenshot={(N) => be(P.id, N)}
              onDismissScreenshotError={() => Y(P.id)}
            />
          ) : (
            <div className="flex-1 flex items-center justify-center text-gray-500 text-sm">
              No test case selected.
            </div>
          )}
          <div className={`flex-shrink-0 transition-[margin] duration-200 ease-out ${isPhone ? "hidden" : ""}`} style={{ marginBottom: barHidden ? -46 : 0 }}>
            <TesterTabBar
              names={tabNames}
              active={viewTab}
              onSelect={(n) => {
                setOtherOpen(false);
                setViewTab(n);
              }}
              extra={{ active: otherOpen, count: other.rows.length, onClick: () => setOtherOpen(true) }}
              me={t}
              stats={tabStats}
              lockOthers={true}
            />
          </div>
        </div>
        {P && !otherOpen && (
          <ChatDock mode={chat.mode} open={chat.open} onClose={chat.close}>
            <DiscussionThread
              session={e}
              testCaseId={P.id}
              myName={t}
              myRole="tester"
              aboutTester={viewTab || t}
              onSeen={discussionUnread.seen}
              active={chat.visible}
              actions={chat.actions}
            />
          </ChatDock>
        )}
        <DiscussionPopup
          popup={popups.popup}
          phone={isPhone}
          spot={popupSpot({ mode: chat.mode, open: chat.open, phone: isPhone })}
          onDismiss={popups.dismiss}
          onOpen={() => {
            setOtherOpen(false);
            g(popups.popup.testCaseId);
            if (chat.mode === "panel") chat.setOpen(true);
            popups.dismiss();
          }}
        />
        <FocusModeModal
          open={F}
          onClose={() => se(false)}
          testCases={r.map((N) => ({
            __id: N.id,
            __rowNum: N.row_num,
            ID: N.test_id,
            Title: N.title,
            Module: N.module,
            Feature: N.feature,
          }))}
          currentFocusedIds={W}
          onApply={(N) => V(N)}
          sheetUrl={e.sheet_url || ""}
        />
        <TesterSampleFilesBar
          chat={{
            open: chat.open,
            unread: (P ? (discussionUnread.unread[P.id] || 0) > 0 : false),
            showButton: chat.mode === "panel" && !isPhone && !!P && !otherOpen,
            onToggle: () => chat.setOpen(!chat.open),
            onClose: chat.close,
          }}
          sessionId={e.id}
          overviewUrl={e.report_key ? managerUrl(e.id, e.report_key) : null}
          lowered={barHidden}
          phone={isPhone}
          openRequest={phoneRequest}
          onRequestHandled={() => setPhoneRequest(null)}
          onAttention={setAttn}
          onOptions={() => setOptionsSignal((x) => x + 1)}
          sessionName={e.name}
          myName={t}
          role="tester"
          testCases={r}
          onOpenPing={(pg) => {
            if (pg.tester_tab && tabNames.includes(pg.tester_tab)) setViewTab(pg.tester_tab);
            g(pg.test_case_id);
          }}
        />
        {isPhone && (
          <Fragment>
            <PhoneTesterSheet
              open={phoneTesterOpen}
              onClose={() => setPhoneTesterOpen(false)}
              names={tabNames}
              active={viewTab}
              me={t}
              stats={tabStats}
              onSelect={(n) => {
                setOtherOpen(false);
                setViewTab(n);
              }}
            />
            <PhoneMoreSheet
              onChat={P && !otherOpen ? () => chat.setOpen(true) : null}
              chatUnread={(P ? (discussionUnread.unread[P.id] || 0) > 0 : false)}
              open={phoneMoreOpen}
              onClose={() => setPhoneMoreOpen(false)}
              attention={attn}
              hasReadme={attn.hasReadme}
              hasFiles={attn.hasFiles}
              overviewUrl={e.report_key ? managerUrl(e.id, e.report_key) : null}
              onOpen={setPhoneRequest}
              onOptions={() => setOptionsSignal((x) => x + 1)}
              onOther={() => setOtherOpen(true)}
              otherCount={other.rows.length}
            />
          </Fragment>
        )}
      </div>
      </div>
    </TestNavContext.Provider>
    </TestLinkContext.Provider>
    </ProfileEmojiContext.Provider>
    </PeopleContext.Provider>
    </BaseUrlContext.Provider>
  );
}
// ── shared side panel pieces ──────────────────────────────────────
// Tests are grouped by module (in the order each module first appears). The
// keyboard navigation uses the same order, so ↓/J always goes to the row below.
// Grouped by module (default) or a plain list in sheet order. Remembered on this device.
// Developer notes on individual steps (table: dev_step_notes, see create-dev-step-notes.sql).
// Loaded per session and kept live; if the table doesn't exist yet the feature simply stays hidden.
function useDevStepNotes(sessionId) {
  // Replies are tied to the tester whose step note they answer (tester_name). Older replies have no
  // tester ("") and show for everyone. If the tester_name column hasn't been added yet
  // (dev-step-replies-per-tester.sql), replies keep working the old way.
  let [rows, setRows] = useState([]);
  let [ok, setOk] = useState(false);
  let [perTester, setPerTester] = useState(false);
  let timers = useRef({});
  let keyOf = (r) => `${r.test_case_id}|${r.developer_name}|${r.step_key}|${r.tester_name || ""}`;
  useEffect(() => {
    if (!supabase || !sessionId) return;
    let live = true;
    (async () => {
      let { data, error } = await supabase.from("dev_step_notes").select("*").eq("session_id", sessionId);
      if (!live) return;
      if (error) {
        console.warn("Developer step notes unavailable (run create-dev-step-notes.sql):", error.message);
        setOk(false);
        return;
      }
      let probe = await supabase.from("dev_step_notes").select("tester_name").limit(1);
      if (!live) return;
      setPerTester(!probe.error);
      setOk(true);
      setRows(data || []);
    })();
    let ch = supabase
      .channel(`dev-step-notes-${sessionId}`)
      .on("postgres_changes", { event: "*", schema: "public", table: "dev_step_notes", filter: `session_id=eq.${sessionId}` }, (pl) => {
        setRows((rs) => {
          if (pl.eventType === "DELETE") return rs.filter((r) => keyOf(r) !== keyOf(pl.old || {}));
          return [...rs.filter((r) => keyOf(r) !== keyOf(pl.new)), pl.new];
        });
      })
      .subscribe();
    return () => {
      live = false;
      supabase.removeChannel(ch);
    };
  }, [sessionId]);
  let save = (testId, dev, key, note, tester = "") => {
    let row = { session_id: sessionId, test_case_id: testId, developer_name: dev, step_key: String(key), note, updated_at: new Date().toISOString() };
    if (perTester) row.tester_name = tester || "";
    let k = keyOf(row);
    setRows((rs) => {
      let rest = rs.filter((r) => keyOf(r) !== k);
      return note.trim() ? [...rest, row] : rest;
    });
    clearTimeout(timers.current[k]);
    timers.current[k] = setTimeout(async () => {
      let del = supabase.from("dev_step_notes").delete().eq("test_case_id", testId).eq("developer_name", dev).eq("step_key", String(key));
      if (perTester) del = del.eq("tester_name", row.tester_name);
      let { error } = note.trim()
        ? await supabase
            .from("dev_step_notes")
            .upsert(row, { onConflict: perTester ? "test_case_id,developer_name,step_key,tester_name" : "test_case_id,developer_name,step_key" })
        : await del;
      if (error) console.error("Saving developer step note failed:", error);
    }, 600);
  };
  let forTest = (testId) => rows.filter((r) => r.test_case_id === testId);
  // Replies a given tester should see: the ones written for them, plus older replies meant for everyone.
  let forTester = (testId, tester) => forTest(testId).filter((r) => !r.tester_name || r.tester_name === tester);
  return { ok, forTest, forTester, save };
}
// Side panel width: drag its right edge between 340px and 540px. Shared by both portals, saved on this device.
var SIDEBAR_MIN = 340;
var SIDEBAR_MAX = 540;
function useSidebarWidth() {
  let [w, setW] = useState(() => {
    try {
      let v = parseInt(localStorage.getItem("uat-pro-sidebar-width"), 10);
      return v >= SIDEBAR_MIN && v <= SIDEBAR_MAX ? v : SIDEBAR_MIN;
    } catch {
      return SIDEBAR_MIN;
    }
  });
  let set = (v) => {
    let c = Math.round(Math.min(SIDEBAR_MAX, Math.max(SIDEBAR_MIN, v)));
    setW(c);
    try {
      localStorage.setItem("uat-pro-sidebar-width", String(c));
    } catch {}
  };
  return [w, set];
}
function SidebarResizeHandle({ width, setWidth }) {
  let [drag, setDrag] = useState(false);
  let start = (ev) => {
    ev.preventDefault();
    let x0 = ev.clientX;
    let w0 = width;
    setDrag(true);
    let move = (e2) => setWidth(w0 + (e2.clientX - x0));
    let up = () => {
      setDrag(false);
      window.removeEventListener("pointermove", move);
      window.removeEventListener("pointerup", up);
      document.body.style.cursor = "";
      document.body.style.userSelect = "";
    };
    document.body.style.cursor = "col-resize";
    document.body.style.userSelect = "none";
    window.addEventListener("pointermove", move);
    window.addEventListener("pointerup", up);
  };
  return (
    <div
      role="separator"
      aria-orientation="vertical"
      aria-label="Resize test list"
      aria-valuemin={SIDEBAR_MIN}
      aria-valuemax={SIDEBAR_MAX}
      aria-valuenow={width}
      tabIndex={0}
      onPointerDown={start}
      onDoubleClick={() => setWidth(SIDEBAR_MIN)}
      onKeyDown={(ev) => {
        if (ev.key === "ArrowLeft" || ev.key === "ArrowRight") {
          ev.preventDefault();
          ev.stopPropagation();
          setWidth(width + (ev.key === "ArrowRight" ? 20 : -20));
        }
      }}
      title="Drag to resize · double-click to reset"
      className="group absolute top-0 bottom-0 -right-1 w-2 z-20 cursor-col-resize focus:outline-none"
    >
      <span
        className={`absolute top-0 bottom-0 left-1/2 -translate-x-1/2 w-0.5 transition-colors ${drag ? "bg-gray-400" : "bg-transparent group-hover:bg-gray-600 group-focus-visible:bg-gray-400"}`}
      />
    </div>
  );
}
// Plain list in sheet order (default) or grouped by module. Remembered on this device.
// Phones: hide the tester tabs bar while the page is scrolling, and bring it back once scrolling has
// stopped for a second. The floating buttons move down with it.
function useHideOnScroll(enabled) {
  let [hidden, setHidden] = useState(false);
  useEffect(() => {
    if (!enabled) {
      setHidden(false);
      return;
    }
    let timer = null;
    let quietUntil = 0; // ignore scrolls caused by the bar itself sliding (the content area resizes)
    let last = new WeakMap();
    let onScroll = (ev) => {
      let el = ev.target === document ? document.scrollingElement : ev.target;
      if (!el || typeof el.scrollTop !== "number") return;
      let prev = last.get(el);
      last.set(el, el.scrollTop);
      if (Date.now() < quietUntil) return;
      if (prev !== undefined && Math.abs(el.scrollTop - prev) < 2) return; // sideways or tiny moves
      setHidden(true);
      clearTimeout(timer);
      timer = setTimeout(() => {
        quietUntil = Date.now() + 400;
        setHidden(false);
      }, 1000);
    };
    document.addEventListener("scroll", onScroll, true);
    return () => {
      document.removeEventListener("scroll", onScroll, true);
      clearTimeout(timer);
    };
  }, [enabled]);
  return hidden;
}
function useListGrouped() {
  let [g, setG] = useState(() => {
    try {
      return localStorage.getItem("uat-pro-list-grouped") === "1";
    } catch {
      return false;
    }
  });
  let set = (v) => {
    setG(v);
    try {
      localStorage.setItem("uat-pro-list-grouped", v ? "1" : "0");
    } catch {}
  };
  return [g, set];
}
var groupByModule = (list) => {
  let order = [];
  let map = {};
  (list || []).forEach((t) => {
    let m = String(t.module || "").trim() || "Other";
    if (!map[m]) {
      map[m] = [];
      order.push(m);
    }
    map[m].push(t);
  });
  return order.map((m) => ({ module: m, items: map[m] }));
};
var sortByModuleGroups = (list) => groupByModule(list).flatMap((g) => g.items);
// Short label for a person in the mini badges: the first two letters of their name ("Sitong" → "Si").
var nameInitials = (n) => {
  let t = String(n || "").trim().replace(/\s+/g, "");
  return t ? t.charAt(0).toUpperCase() + t.charAt(1).toLowerCase() : "";
};
// Show the full test title as a tooltip, but only when the row truncates it.
var truncatedTitleTip = (ev) => {
  let row = ev.currentTarget;
  let el = row.querySelector("[data-ttl]");
  if (!el) return;
  // data-tip (not title) so only the app's tooltip appears, never the browser's.
  if (el.scrollWidth > el.clientWidth + 1) row.setAttribute("data-tip", el.getAttribute("data-ttl"));
  else row.removeAttribute("data-tip");
};
function StatusDot({ status }) {
  let st = status || "Not Tested";
  let cfg = getTesterStatus(st);
  return (
    <span
      title={cfg.label}
      className={`w-2 h-2 rounded-full flex-shrink-0 ${st === "Not Tested" ? "border-[1.5px] border-gray-500" : cfg.dot}`}
    />
  );
}
function StatusSplitBar({ counts }) {
  let segs = [
    ["Pass", "bg-green-500"],
    ["Fail", "bg-red-500"],
    ["Blocked", "bg-orange-500"],
    ["Needs Review", "bg-yellow-500"],
  ];
  return (
    <div className="flex h-1.5 gap-0.5 rounded-full overflow-hidden bg-gray-800">
      {segs.map(([k, c]) => (counts[k] ? <div key={k} className={c} style={{ flex: counts[k] }} /> : null))}
      {counts["Not Tested"] ? <div style={{ flex: counts["Not Tested"] }} /> : null}
    </div>
  );
}
function SidebarIconButton({ active, onClick, title, children }) {
  return (
    <button
      onClick={onClick}
      title={title}
      aria-pressed={!!active}
      className={`flex-shrink-0 w-8 h-8 flex items-center justify-center rounded-sm border transition-colors ${active ? "bg-gray-800 border-gray-500 text-gray-100" : "bg-gray-950 border-gray-800 text-gray-400 hover:text-gray-100 hover:border-gray-700"}`}
    >
      {children}
    </button>
  );
}
function ModuleGroupedList({ items, allTests, statusOf, selectedId, renderRow, grouped = true }) {
  let [collapsed, setCollapsed] = useState({});
  let selModuleNow = (() => {
    let t = (allTests || []).find((x) => x.id === selectedId);
    return t ? String(t.module || "").trim() || "Other" : null;
  })();
  // Moving to a test inside a folded group opens that group. Folding the open test's group is fine.
  useEffect(() => {
    if (selModuleNow) setCollapsed((c) => (c[selModuleNow] ? { ...c, [selModuleNow]: false } : c));
  }, [selectedId]);
  if (!grouped || sameModuleForAll(allTests)) {
    return <div className="p-1.5 flex flex-col gap-px">{items.map(renderRow)}</div>;
  }
  return (
    <div className="p-1.5 flex flex-col gap-px">
      {groupByModule(items).map((g, gi) => {
        let closed = !!collapsed[g.module];
        let all = (allTests || []).filter((t) => (String(t.module || "").trim() || "Other") === g.module);
        let done = all.filter((t) => (statusOf(t) || "Not Tested") !== "Not Tested").length;
        return (
          <Fragment key={g.module}>
            <button
              onClick={() => setCollapsed((c) => ({ ...c, [g.module]: !closed }))}
              aria-expanded={!closed}
              className={`sticky top-0 z-10 w-full flex items-center gap-1.5 px-2 py-1.5 ${gi ? "mt-2" : ""} mb-0.5 text-xs font-semibold text-gray-200 bg-gray-950 hover:bg-gray-800 rounded-sm text-left`}
            >
              <ChevronRight className={`w-3.5 h-3.5 text-gray-500 transition-transform ${closed ? "" : "rotate-90"}`} />
              <span className="truncate">{g.module}</span>
              <span className="ml-auto tabular-nums text-gray-500">
                {done}/{all.length}
              </span>
            </button>
            {!closed && g.items.map(renderRow)}
          </Fragment>
        );
      })}
    </div>
  );
}
// Shown under a filtered test list: how many are showing, and one click to clear every filter.
function ShowAllFooter({ shown, total, onShowAll }) {
  return (
    <div className="mx-1.5 mt-1 mb-4 pt-3 border-t border-gray-800 flex items-center justify-between gap-2 px-1.5 text-xs">
      <span className="text-gray-500">
        Showing {shown} of {total}
      </span>
      <button
        onClick={onShowAll}
        className="h-7 px-2.5 rounded-sm border border-gray-700 text-gray-200 hover:bg-gray-800 hover:border-gray-600"
        title="Clear the filters, search and focus"
      >
        Show all
      </button>
    </div>
  );
}
function SidebarFooter({ name, role, onSettings, grouped, onToggleGrouped, onCollapse }) {
  return (
    <div className="border-t border-gray-800 pl-3 pr-2 py-2 flex items-center gap-2 text-sm">
      {onCollapse && (
        <button
          onClick={onCollapse}
          className="w-7 h-7 flex items-center justify-center rounded-sm text-gray-400 hover:bg-gray-800 hover:text-gray-100 flex-shrink-0"
          title="Collapse"
          aria-label="Collapse the test list"
        >
          <PanelLeftClose className="w-4 h-4" />
        </button>
      )}
      <Avatar name={name} role={role === "Developer" ? "dev" : "tester"} size={20} />
      <span className="font-semibold text-gray-100 truncate">{name}</span>
      <span
        className="flex-shrink-0 text-[10.5px] font-semibold px-1.5 py-px rounded-sm border border-gray-700 text-gray-100"
        title={
          role === "Tester"
            ? "You’re in the tester portal: record results for your tests"
            : "You’re in the developer portal: review results and mark fixes"
        }
      >
        {role}
      </span>
      <span className="flex-1" />
      {onToggleGrouped && (
        <button
          onClick={() => onToggleGrouped(!grouped)}
          className="w-7 h-7 flex items-center justify-center rounded-sm text-gray-400 hover:bg-gray-800 hover:text-gray-100"
          title={grouped ? "Show as a plain list in sheet order" : "Group by module"}
          aria-label={grouped ? "Show as a plain list" : "Group by module"}
        >
          {grouped ? <LayoutList className="w-4 h-4" /> : <List className="w-4 h-4" />}
        </button>
      )}
    </div>
  );
}
function FocusChip({ count, total, onClear }) {
  return (
    <div className="flex items-center gap-2 px-2.5 py-1.5 bg-gray-800/60 border border-gray-700 rounded-sm text-xs">
      <Filter className="w-3.5 h-3.5 text-gray-400 flex-shrink-0" />
      <span className="text-gray-200">
        Focused: {count} of {total}
      </span>
      <button onClick={onClear} className="ml-auto text-gray-400 hover:text-gray-100 transition-colors" title="Clear focus filter">
        <X className="w-3.5 h-3.5" />
      </button>
    </div>
  );
}
function TesterSidebar({
  open: e,
  onClose: t,
  sessionName: a,
  myName: r,
  viewName: vn = r,
  onLogout: o,
  onReset: s,
  testCases: l,
  findings: i,
  completed: u,
  visibleCases: d,
  reviewFixIds: c,
  fixPendingIds: fixPendingIds = new Set(),
  wipByTest: p,
  selectedId: h,
  onSelect: b,
  search: _,
  setSearch: S,
  searchOpen: I,
  setSearchOpen: x,
  filterStatus: g,
  setFilterStatus: v,
  filterPriority: fp = "All",
  setFilterPriority: setFp = () => {},
  filterFocusArea: ff = "All",
  setFilterFocusArea: setFf = () => {},
  scope: k,
  setScope: C,
  focusedIds: m,
  unread = {},
  onClearFocus: f,
  onOpenFocusModal: w,
  baseUrl: T,
  setBaseUrl: A,
  hasBaseUrlOverride: j,
  resetBaseUrl: M,
  listGrouped = true,
  setListGrouped = () => {},
  optionsSignal = 0,
}) {
  let [W, V] = useState(false);
  let [F, se] = useState(false);
  let [E, D] = useState(false);
  // Phone: the More sheet's Options tile opens this panel's Options dialog.
  useEffect(() => {
    if (optionsSignal) D((v) => !v);
  }, [optionsSignal]);
  useEffect(() => {
    window.dispatchEvent(new CustomEvent("uat-options-state", { detail: !!E }));
  }, [E]);
  let mobile = useIsMobile(MOBILE_BREAKPOINT);
  let [sideW, setSideW] = useSidebarWidth();
  let priorityOptions = sortPriorities(Array.from(new Set(l.map((O) => O.priority).filter(Boolean))));
  let focusOptions = Array.from(new Set(l.map((O) => O.focus).filter(Boolean))).sort((O, B) => O.localeCompare(B));
  let hasNoPriority = priorityOptions.length > 0 && l.some((O) => !O.priority);
  let hasNoFocus = focusOptions.length > 0 && l.some((O) => !O.focus);
  if (!e && !mobile) {
    return null;
  }
  let counts = {};
  l.forEach((O) => {
    let st = i[O.id]?.status || "Not Tested";
    counts[st] = (counts[st] || 0) + 1;
  });
  let failed = counts.Fail || 0;
  let suggestedCount = l.filter((O) => !O.initial_tester || O.initial_tester === vn).length;
  let retestCount = vn === r && c ? c.size : 0;
  let renderRow = (O) => {
    let B = i[O.id];
    let ne = B?.status || "Not Tested";
    let ie = O.id === h;
    let ue = c && c.has(O.id);
    let pe = (p && p[O.id]) || [];
    let pend = !ue && fixPendingIds.has(O.id);
    let upd = sheetUpdateUnseen(O, B);
    return (
      <button
        data-tc-id={O.id}
        key={O.id}
        onClick={() => { b(O.id); if (mobile) t(); }}
        onMouseOver={truncatedTitleTip}
        className={`w-full flex items-center gap-2 px-2 py-1.5 min-h-[32px] rounded-sm text-left transition-colors ${ie ? "bg-gray-800" : "hover:bg-gray-800/50"}`}
      >
        <StatusDot status={ne} />
        <span className="font-mono text-[11px] text-gray-500 flex-shrink-0">{O.test_id || "—"}</span>
        <span
          data-ttl={O.title || "Untitled"}
          className={`flex-1 min-w-0 truncate text-[13px] ${ie ? "text-gray-100 font-medium" : "text-gray-400"}`}
        >
          {O.title || "Untitled"}
        </span>
        {O.priority && (
          <span className="font-mono text-[10px] text-gray-500 flex-shrink-0" title={`Priority: ${O.priority}`}>
            {O.priority}
          </span>
        )}
        {upd && (
          <span
            className="flex-shrink-0 text-gray-400"
            title="Steps or expected results changed in the sheet since you last worked on this test"
          >
            <Pencil className="w-3.5 h-3.5" />
          </span>
        )}
        {unread[O.id] > 0 && (
          <span className="flex-shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded-sm bg-emerald-500/20 text-emerald-300" title="New messages in the discussion">
            {unread[O.id]} new
          </span>
        )}
        {ue && (
          <span className="flex-shrink-0 text-sky-400" title="A dev marked this fixed after your last edit, re-test when you can.">
            <RefreshCw className="w-4 h-4" />
          </span>
        )}
        {pend && (
          <span
            className="flex-shrink-0 text-gray-500"
            title="A developer has fixed this, but it isn’t on the test site yet. No need to re-test for now."
          >
            <Clock className="w-3.5 h-3.5" />
          </span>
        )}
        {pe.length > 0 && (
          <span
            className="flex-shrink-0 text-[10px] font-medium px-1 py-0.5 rounded-sm bg-wip-600/20 text-wip-300"
            title={pe.length > 1 ? `In progress: ${pe.join(", ")}` : `${pe[0]} is working on a fix`}
          >
            {pe.map(nameInitials).join(" ")}
          </span>
        )}
      </button>
    );
  };
  return (
    <Fragment>
    {mobile && (
      <div
        className={`fixed inset-0 z-30 bg-black/50 transition-opacity duration-300 ${e ? "opacity-100" : "opacity-0 pointer-events-none"}`}
        onClick={t}
        aria-hidden="true"
      />
    )}
    <aside
      className={`bg-gray-900 border-r border-gray-800 flex flex-col ${mobile ? `overflow-hidden fixed inset-y-0 left-0 z-40 w-[min(320px,88vw)] shadow-2xl transition-transform duration-300 ease-out ${e ? "translate-x-0" : "-translate-x-[calc(100%+48px)]"}` : "relative flex-shrink-0"}`}
      style={mobile ? undefined : { width: sideW }}
      aria-hidden={mobile && !e ? true : undefined}
    >
      {!mobile && <SidebarResizeHandle width={sideW} setWidth={setSideW} />}
      <div className="px-3 pt-3 pb-3 border-b border-gray-800 flex flex-col gap-2.5">
        <div className="flex items-center gap-1.5 min-w-0 min-h-[28px]">
          <h2 className="flex-1 min-w-0 truncate text-sm font-semibold text-gray-100">{a}</h2>
          <button
            onClick={t}
            className="-mr-1 w-7 h-7 flex items-center justify-center rounded-sm text-gray-400 hover:bg-gray-800 hover:text-gray-100 flex-shrink-0"
            title="Hide test list"
            aria-label="Hide the test list"
          >
            <PanelLeftClose className="w-4 h-4" />
          </button>
        </div>
        <div
          title={`${counts.Pass || 0} pass · ${failed} fail · ${counts.Blocked || 0} blocked · ${counts["Needs Review"] || 0} needs review · ${counts["Not Tested"] || 0} not tested`}
        >
          <StatusSplitBar counts={counts} />
          <div className="flex items-center justify-between text-xs text-gray-400 mt-1.5">
            <span>
              {vn !== r && <span className="text-gray-200">{vn}: </span>}
              {u} of {l.length} tested
            </span>
            {failed > 0 && <span className="text-red-400">{failed} failed</span>}
          </div>
        </div>
        {/* Only show the Suggested / All switch when the sheet's Tester column actually narrows the list. */}
        {suggestedCount < l.length && (
          <div className="flex bg-gray-800 p-0.5 rounded-sm text-xs" role="group" aria-label="Scope">
            <button
              onClick={() => C("mine")}
              aria-pressed={k === "mine"}
              title={`Tests the sheet’s Tester column suggests for ${vn === r ? "you" : vn}`}
              className={`flex-1 py-1 rounded-sm transition-colors ${k === "mine" ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}
            >
              Suggested <span className="tabular-nums opacity-60">{suggestedCount}</span>
            </button>
            <button
              onClick={() => C("all")}
              aria-pressed={k === "all"}
              title="Every test in this session"
              className={`flex-1 py-1 rounded-sm transition-colors ${k === "all" ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}
            >
              All <span className="tabular-nums opacity-60">{l.length}</span>
            </button>
          </div>
        )}
        {I ? (
          <SidebarSearch value={_} onChange={S} onClose={() => x(false)} />
        ) : (
          <div className="flex gap-1.5">
            <SidebarIconButton
              active={!!_}
              onClick={() => x(true)}
              title={`Search test cases (${SEARCH_SHORTCUT_LABEL})`}
            >
              <Search className="w-4 h-4" />
            </SidebarIconButton>
            <SidebarIconButton
              active={!!m}
              onClick={w}
              title={m ? `Focus filter active (${m.size} tests)` : "Focus on a subset of tests"}
            >
              <Filter className="w-4 h-4" />
            </SidebarIconButton>
            <FilterSelect value={g} onChange={v} active={g !== "All"}>
              <option value="All">All statuses</option>
              {TESTER_STATUSES.map((O) => (
                <option value={O.value} key={O.value}>
                  {O.label}
                </option>
              ))}
              {vn === r && <option value="__retest">Ready to retest</option>}
            </FilterSelect>
          </div>
        )}
        {(priorityOptions.length > 0 || focusOptions.length > 0) && (
          <div className="flex gap-1.5">
            {priorityOptions.length > 0 && (
              <FilterSelect value={fp} onChange={setFp} active={fp !== "All"}>
                <option value="All">All priorities</option>
                {priorityOptions.map((O) => (
                  <option value={O} key={O}>
                    {O} ({l.filter((B) => B.priority === O).length})
                  </option>
                ))}
                {hasNoPriority && <option value="">No priority</option>}
              </FilterSelect>
            )}
            {focusOptions.length > 0 && (
              <FilterSelect value={ff} onChange={setFf} active={ff !== "All"}>
                <option value="All">All focus areas</option>
                {focusOptions.map((O) => (
                  <option value={O} key={O}>
                    {O} ({l.filter((B) => B.focus === O).length})
                  </option>
                ))}
                {hasNoFocus && <option value="">No focus area</option>}
              </FilterSelect>
            )}
          </div>
        )}
        {m && <FocusChip count={m.size} total={l.length} onClear={f} />}
        {retestCount > 0 && (
          <button
            onClick={() => v(g === "__retest" ? "All" : "__retest")}
            className="self-start flex items-center gap-1.5 text-xs text-sky-300 hover:underline"
            title={g === "__retest" ? "Click again to show all tests" : "Show only tests a dev fixed after your last edit"}
          >
            <RefreshCw className="w-3.5 h-3.5" />
            {retestCount} ready to retest
            {g === "__retest" ? " · showing" : ""}
          </button>
        )}
      </div>
      <div className="flex-1 overflow-y-auto">
        {d.length === 0 ? (
          <EmptyState
            hasAnyTests={l.length > 0}
            suggestions={[
              k === "mine" &&
                l.length > 0 && {
                  label: "Show all tests instead",
                  onClick: () => C("all"),
                },
              m && {
                label: "Clear focus",
                onClick: f,
              },
              g !== "All" && {
                label: "Clear status filter",
                onClick: () => v("All"),
              },
              fp !== "All" && {
                label: "Clear priority filter",
                onClick: () => setFp("All"),
              },
              ff !== "All" && {
                label: "Clear focus area filter",
                onClick: () => setFf("All"),
              },
              _ && {
                label: "Clear search",
                onClick: () => S(""),
              },
            ]}
          />
        ) : (
          <ModuleGroupedList
            items={d}
            allTests={l}
            statusOf={(O) => i[O.id]?.status}
            selectedId={h}
            renderRow={renderRow}
            grouped={listGrouped}
          />
        )}
        {d.length > 0 && (g !== "All" || fp !== "All" || ff !== "All" || _ || m) && (
          <ShowAllFooter
            shown={d.length}
            total={k === "mine" ? l.filter((O) => !O.initial_tester || O.initial_tester === vn).length : l.length}
            onShowAll={() => {
              v("All");
              setFp("All");
              setFf("All");
              S("");
              x(false);
              if (m) f();
            }}
          />
        )}
      </div>
      <SidebarFooter name={r} role="Tester" onSettings={() => D(true)} grouped={listGrouped} onToggleGrouped={sameModuleForAll(l) ? null : setListGrouped} />
      <SettingsModal
        open={!!E}
        baseUrl={T}
        setBaseUrl={A}
        hasBaseUrlOverride={j}
        resetBaseUrl={M}
        myName={r}
        roleLabel="Signed in"
        myRole="tester"
        onSwitchRequested={() => V(true)}
        onResetRequested={s ? () => se(true) : undefined}
        resetDescription="Delete every status, severity, note, observation, step check, recording, and screenshot in your own tab. Other testers' tabs are not affected."
        onClose={() => D(false)}
      />
      {W && (
        <ConfirmDialog
          title="Switch user?"
          message="You'll be returned to the role picker and signed out. Your saved progress for this session isn't affected."
          confirmLabel="Switch"
          onConfirm={() => {
            V(false);
            o();
          }}
          onCancel={() => V(false)}
        />
      )}
      {F && (
        <ConfirmDialog
          title="Reset all your inputs?"
          message="Every status, severity, note, observation, step check, recording, and screenshot you've logged in this session will be permanently deleted. This action cannot be undone."
          confirmLabel="Reset everything"
          danger={true}
          onConfirm={() => {
            se(false);
            s();
          }}
          onCancel={() => se(false)}
        />
      )}
    </aside>
    </Fragment>
  );
}
// ── test detail building blocks ──────────────────────────────────
var STATUS_UI = {
  Pass: { key: "P", icon: CircleCheck, on: "bg-green-600 border-green-600 text-white", ic: "text-green-400" },
  Fail: { key: "F", icon: CircleX, on: "bg-red-500 border-red-500 text-white", ic: "text-red-400" },
  Blocked: { key: "B", icon: CircleAlert, on: "bg-orange-500 border-orange-500 text-gray-950", ic: "text-orange-400" },
  "Needs Review": { key: "R", icon: CircleHelp, on: "bg-yellow-500 border-yellow-500 text-white", ic: "text-yellow-400" },
};
var isTypingTarget = (t) => !!(t && t.closest && t.closest('input, textarea, select, [contenteditable="true"], [contenteditable=""]'));
var anyModalOpen = () => !!document.querySelector('[role="dialog"][aria-modal="true"], .fixed.inset-0.z-50');
function StatusPill({ status }) {
  let st = status || "Not Tested";
  let cfg = getTesterStatus(st);
  let ui = STATUS_UI[st];
  let Icon = ui ? ui.icon : Clock;
  return (
    <span className={`inline-flex items-center gap-1 px-2 py-1 text-xs font-medium border rounded-sm whitespace-nowrap ${cfg.badge}`}>
      <Icon className="w-3.5 h-3.5" />
      {cfg.label}
    </span>
  );
}
// When the test list is hidden (desktop), the test header offers: show the list, previous / next test.
var TestNavContext = createContext(null);
function TestNav() {
  let nav = useContext(TestNavContext);
  if (!nav) return null;
  let btn = "w-6 h-6 inline-flex items-center justify-center rounded-sm text-gray-400 hover:bg-gray-800 hover:text-gray-100 disabled:opacity-30 disabled:hover:bg-transparent";
  return (
    <div className="flex items-center gap-0.5 mr-1 pr-2 border-r border-gray-800">
      <button className={btn} onClick={nav.onShowList} title="Show test list" aria-label="Show test list">
        <PanelLeftOpen className="w-4 h-4" />
      </button>
      <button className={btn} onClick={nav.onPrev || undefined} disabled={!nav.onPrev} title="Previous test" aria-label="Previous test">
        <ChevronLeft className="w-4 h-4" />
      </button>
      <span className="px-0.5 text-[11px] tabular-nums text-gray-500">
        {nav.pos} / {nav.total}
      </span>
      <button className={btn} onClick={nav.onNext || undefined} disabled={!nav.onNext} title="Next test" aria-label="Next test">
        <ChevronRight className="w-4 h-4" />
      </button>
    </div>
  );
}
function TestCrumb({ tc: e }) {
  return (
    <div className="flex items-center gap-x-1.5 gap-y-1 flex-wrap text-xs text-gray-500">
      <span className="font-mono font-medium text-gray-300" title={e.row_num ? `Sheet row ${e.row_num}` : undefined}>
        {e.test_id || "—"}
      </span>
      {(e.module || (e.feature && e.feature !== "—")) && (
        <span>
          {e.module}
          {e.module && e.feature && e.feature !== "—" ? " › " : ""}
          {e.feature && e.feature !== "—" ? e.feature : ""}
        </span>
      )}
      {e.initial_tester && <span>· Assigned to {e.initial_tester}</span>}
      {e.priority && (
        <span className="font-mono text-[11px] px-1 border border-gray-700 rounded-sm text-gray-300" title={`Priority: ${e.priority}`}>
          {e.priority}
        </span>
      )}
      {e.focus && (
        <span className="px-1.5 border border-gray-700 rounded-sm text-gray-300" title={`Focus area: ${e.focus}`}>
          {e.focus}
        </span>
      )}
      {e.dev_branch_name && (
        <span className="inline-flex items-center gap-1 px-1.5 border border-gray-700 rounded-sm text-gray-300" title={`Dev branch: ${e.dev_branch_name}`}>
          <GitBranch className="w-3 h-3" />
          <span className="font-mono">{e.dev_branch_name}</span>
        </span>
      )}
    </div>
  );
}
// Options menu at the right of the test header (after a divider): share link + clear entry.
function TestOptionsMenu({ tc, clearLabel, clearTitle, clearMessage, onClear }) {
  let mk = useContext(TestLinkContext);
  let [open, setOpen] = useState(false);
  let [copied, setCopied] = useState(false);
  let [confirm, setConfirm] = useState(false);
  let ref = useRef(null);
  useEffect(() => {
    if (!open) return;
    let down = (ev) => ref.current && !ref.current.contains(ev.target) && setOpen(false);
    let key = (ev) => ev.key === "Escape" && setOpen(false);
    document.addEventListener("mousedown", down);
    window.addEventListener("keydown", key);
    return () => {
      document.removeEventListener("mousedown", down);
      window.removeEventListener("keydown", key);
    };
  }, [open]);
  let copy = async () => {
    let u = mk(tc);
    try {
      await navigator.clipboard.writeText(u);
    } catch {
      window.prompt("Copy this link:", u);
    }
    setCopied(true);
    setTimeout(() => {
      setCopied(false);
      setOpen(false);
    }, 900);
  };
  let itemCls = "w-full flex items-center gap-2.5 px-3 py-2 text-left text-[13px] rounded-sm transition-colors";
  return (
    <div className="relative flex-shrink-0" ref={ref}>
      <button
        type="button"
        onClick={() => setOpen(!open)}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label="More options"
        title={open ? undefined : "More options"}
        className={`w-8 h-8 flex items-center justify-center rounded-sm border transition-colors ${open ? "bg-gray-800 border-gray-600 text-gray-100" : "border-transparent text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
      >
        <Ellipsis className="w-5 h-5" />
      </button>
      {open && (
        <div role="menu" className="absolute right-0 top-full mt-1 z-40 w-64 p-1 bg-gray-900 border border-gray-700 rounded-sm shadow-2xl">
          {mk && tc?.test_id && (
            <button role="menuitem" onClick={copy} className={`${itemCls} ${copied ? "text-green-400" : "text-gray-200 hover:bg-gray-800"}`}>
              {copied ? <Check className="w-4 h-4" strokeWidth={3} /> : <Link className="w-4 h-4 text-gray-400" />}
              {copied ? "Link copied" : "Copy link to this test"}
            </button>
          )}
          {onClear && (
            <Fragment>
              <div className="my-1 border-t border-gray-800" />
              <button
                role="menuitem"
                onClick={() => {
                  setOpen(false);
                  setConfirm(true);
                }}
                className={`${itemCls} text-red-400 hover:bg-red-500/10`}
              >
                <Trash2 className="w-4 h-4" />
                {clearLabel}
              </button>
            </Fragment>
          )}
        </div>
      )}
      {confirm && (
        <ConfirmDialog
          title={clearTitle}
          message={clearMessage}
          confirmLabel="Clear"
          danger={true}
          onConfirm={() => {
            setConfirm(false);
            onClear();
          }}
          onCancel={() => setConfirm(false)}
        />
      )}
    </div>
  );
}
function HeaderRight({ children, menu }) {
  // On phones the status controls take the full width and wrap; the ⋯ menu stays at the end of the first row.
  return (
    <div className="flex items-start sm:items-center gap-3 w-full sm:w-auto">
      <div className="flex-1 min-w-0">{children}</div>
      <div className="hidden sm:block w-px h-6 bg-gray-800 flex-shrink-0" aria-hidden="true" />
      {menu}
    </div>
  );
}
// meta = "Last edit … · Saved", shown under the title.
function DetailHeader({ tc, right, meta = null }) {
  return (
    <div className="rd-detail-wrap flex-shrink-0 border-b border-gray-800 bg-gray-900">
    <div className="rd-detail-head flex flex-wrap items-center gap-x-4 gap-y-2 px-4 sm:px-6 py-3">
      <div className="rd-detail-title min-w-0">
        <div className="flex items-center">
          <TestNav />
          <TestCrumb tc={tc} />
        </div>
        <h1 className="group mt-0.5 text-lg font-semibold leading-snug text-gray-100">
          {tc.title || "Untitled"}
        </h1>
        {meta && <div className="mt-1 flex items-center gap-x-3 gap-y-1 flex-wrap text-xs text-gray-500">{meta}</div>}
      </div>
      {right}
    </div>
    </div>
  );
}
function SectionLabel({ children, hint }) {
  return (
    <div className="text-xs text-gray-400 mb-1.5">
      {children}
      {hint && <span className="text-gray-500"> · {hint}</span>}
    </div>
  );
}
function Callout({ tone = "info", icon: Icon, title, children }) {
  let tones = {
    retest: "bg-sky-500/10 border-sky-500/40 text-sky-200",
    ok: "bg-green-500/10 border-green-500/40 text-green-200",
    bad: "bg-red-500/10 border-red-500/40 text-red-200",
    info: "bg-gray-800/50 border-gray-700 text-gray-300",
  };
  return (
    <div className={`flex items-start gap-2.5 px-3 py-2.5 border rounded-sm text-sm ${tones[tone]}`}>
      {Icon && <Icon className="w-4 h-4 mt-0.5 flex-shrink-0" />}
      <div className="flex-1 min-w-0">
        {title && <div className="font-semibold">{title}</div>}
        {children}
      </div>
    </div>
  );
}
function TwoUp({ children }) {
  let kids = (Array.isArray(children) ? children : [children]).filter(Boolean);
  if (kids.length === 0) return null;
  return <div className={`grid gap-4 ${kids.length > 1 ? "grid-cols-1 sm:grid-cols-2" : "grid-cols-1"}`}>{kids}</div>;
}
function RecordingList({ recordings, onPlay, onRemove }) {
  if (!recordings || recordings.length === 0) return null;
  return (
    <div className="mt-2 flex flex-col gap-1">
      {recordings.map((f, w) => {
        let label = parseRecordingUrl(f.url)?.label || "Link";
        return (
          <div className="group flex items-center gap-2 px-2.5 py-1.5 border border-gray-800 rounded-sm hover:border-gray-700" key={w}>
            <span className="font-mono text-[10.5px] px-1.5 rounded-sm bg-gray-800 text-gray-300 flex-shrink-0">{label}</span>
            <button
              onClick={() => onPlay(w)}
              className="flex-1 min-w-0 truncate text-left text-xs text-gray-400 hover:text-gray-100"
              title="Play in app"
            >
              {f.url}
            </button>
            <button onClick={() => onPlay(w)} className="p-0.5 text-gray-400 hover:text-gray-100 flex-shrink-0" title="Play in app">
              <Play className="w-4 h-4" />
            </button>
            <a
              href={f.url}
              target="_blank"
              rel="noopener noreferrer"
              className="p-0.5 text-gray-500 hover:text-gray-100 flex-shrink-0"
              title="Open in new tab"
            >
              <ExternalLink className="w-3.5 h-3.5" />
            </a>
            {onRemove && (
              <button onClick={() => onRemove(w)} className="p-0.5 text-gray-500 hover:text-gray-100 flex-shrink-0" title="Remove">
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        );
      })}
    </div>
  );
}
function TestDefinitionColumn({ c, p, ro, onToggleStep, onStepNote, stepsCheckLeft = false, devNotes = [], myDevName = null, onDevNote = null }) {
  let has = (v) => v && v !== "—";
  return (
    <div className="flex flex-col gap-5 min-w-0">
      <TwoUp>
        {has(c.pre_conditions) && <DetailField label="Pre-conditions" value={c.pre_conditions} key="pre" />}
        {has(c.test_data) && <DetailField label="Test data" value={c.test_data} key="data" />}
      </TwoUp>
      {(c.steps || []).length > 0 && (
        <div>
          <SectionLabel hint={!ro && onToggleStep ? "tick the box: done, needs review, unable to proceed" : null}>Steps</SectionLabel>
          <div className="flex flex-col gap-1.5">
            {(c.steps || []).map((f, w) => (
              <StepRow
                idx={w}
                step={f}
                state={(p.step_checks || {})[w]}
                note={(p.step_notes || {})[w]}
                onToggle={ro || !onToggleStep ? null : () => onToggleStep(w)}
                onNote={ro || !onStepNote ? null : (j) => onStepNote(w, j)}
                checkLeft={stepsCheckLeft}
                devNotes={devNotes.filter((n) => n.step_key === String(w))}
                myDevName={myDevName}
                onDevNote={onDevNote ? (v) => onDevNote(String(w), v) : null}
                key={w}
              />
            ))}
          </div>
        </div>
      )}
      {has(c.expected_result) && (
        <ExpectedResultChecklist
          value={c.expected_result}
          checks={p.step_checks}
          onToggle={ro || !onToggleStep ? null : (f) => onToggleStep(expectedCheckKey(f))}
          notes={p.step_notes}
          onNote={ro || !onStepNote ? null : (f, w) => onStepNote(f, w)}
          checkLeft={stepsCheckLeft}
        />
      )}
      <TwoUp>
        {has(c.downstream_check) && <DetailField label="Downstream check" value={c.downstream_check} key="down" />}
        {has(c.edge_case) && <DetailField label="Edge case" value={c.edge_case} key="edge" />}
      </TwoUp>
    </div>
  );
}
// ---- Annotated screenshot copies ----
// The original screenshot is never changed. When a tester adds or edits arrows / circles / labels,
// a flattened copy with the drawings baked in is saved next to it (annotated_url), so the findings
// report can link to an image that shows them anywhere. annotated_for records which annotations the
// copy matches, so a stale copy is never used.
var annotationsKey = (a) => JSON.stringify(a || []);
var annotatedCopyFresh = (shot) => !!shot?.annotated_url && shot.annotated_for === annotationsKey(shot.annotations);
var bakeAnnotatedShot = async (shot) => {
  let r = await renderAnnotatedShot(shot);
  if (!r.bytes) throw new Error("Couldn’t read the screenshot to draw its annotations");
  let path = `${shot.path}.annotated-${Date.now()}.jpg`;
  let { error } = await supabase.storage.from("screenshots").upload(path, new Blob([r.bytes], { type: "image/jpeg" }), { contentType: "image/jpeg" });
  if (error) throw error;
  let {
    data: { publicUrl },
  } = supabase.storage.from("screenshots").getPublicUrl(path);
  return { annotated_url: publicUrl, annotated_path: path, annotated_for: annotationsKey(shot.annotations) };
};
// ---------------------------------------------------------------------------
// Discussion: one conversation per test case for the session's testers and developers
// (discussion-threads.sql). The database checks who may read, post, edit (5 minutes) and delete.
// ---------------------------------------------------------------------------
var myUserIdPromise = null;
var currentUserId = () =>
  (myUserIdPromise ||= supabase.auth.getUser().then(({ data }) => data?.user?.id || null, () => null));
var byCreated = (a, b) => new Date(a.created_at) - new Date(b.created_at);
function useDiscussion(sessionId, testCaseId) {
  let [state, setState] = useState({ messages: [], loading: true, error: "" });
  useEffect(() => {
    if (!sessionId || !testCaseId) return;
    let gone = false;
    setState({ messages: [], loading: true, error: "" });
    supabase
      .from("test_case_messages")
      .select("*")
      .eq("test_case_id", testCaseId)
      .order("created_at", { ascending: true })
      .then(({ data, error }) => {
        if (!gone) setState({ messages: data || [], loading: false, error: error ? error.message || "Couldn’t load the discussion" : "" });
      });
    let ch = supabase
      .channel(`discussion-${testCaseId}-${Math.random().toString(36).slice(2)}`)
      .on("postgres_changes", { event: "*", schema: "public", table: "test_case_messages", filter: `test_case_id=eq.${testCaseId}` }, (ev) => {
        setState((st) => {
          let list = st.messages.filter((m) => m.id !== (ev.new?.id || ev.old?.id));
          if (ev.eventType !== "DELETE") list.push(ev.new);
          return { ...st, messages: list.sort(byCreated) };
        });
      })
      .subscribe();
    return () => {
      gone = true;
      supabase.removeChannel(ch);
    };
  }, [sessionId, testCaseId]);
  let upsertLocal = (row) =>
    setState((st) => ({ ...st, messages: [...st.messages.filter((m) => m.id !== row.id), row].sort(byCreated) }));
  let post = async ({ body, myName, myRole, aboutTester, people }) => {
    let { data, error } = await supabase
      .from("test_case_messages")
      .insert({ session_id: sessionId, test_case_id: testCaseId, author_name: myName, author_role: myRole, about_tester: aboutTester || null, body })
      .select()
      .single();
    if (error) throw new Error(error.message || "Couldn’t post the message");
    upsertLocal(data);
    sendPings({ sessionId, testCaseId, from: myName, fromRole: myRole === "dev" ? "developer" : "tester", testerTab: aboutTester || null, field: "Discussion", oldText: "", newText: body, names: people });
    return data;
  };
  let edit = async (id, body) => {
    let { error } = await supabase.rpc("discussion_edit", { msg_id: id, new_body: body });
    if (error) throw new Error(error.message);
    setState((st) => ({ ...st, messages: st.messages.map((m) => (m.id === id ? { ...m, body, edited_at: new Date().toISOString() } : m)) }));
  };
  let remove = async (id) => {
    let { error } = await supabase.rpc("discussion_delete", { msg_id: id });
    if (error) throw new Error(error.message);
    setState((st) => ({ ...st, messages: st.messages.map((m) => (m.id === id ? { ...m, body: "", deleted_at: new Date().toISOString() } : m)) }));
  };
  return { ...state, post, edit, remove };
}
function DiscussionThread({ session, testCaseId, myName, myRole, aboutTester = null, onSeen = () => {}, active = true, actions = null }) {
  let d = useDiscussion(session?.id, testCaseId);
  // The message list scrolls on its own. It follows new messages only while you're at the bottom.
  let listRef = useRef(null);
  let atBottom = useRef(true);
  let onListScroll = () => {
    let el = listRef.current;
    if (el) atBottom.current = el.scrollHeight - el.scrollTop - el.clientHeight < 80;
  };
  let [me, setMe] = useState(null);
  let [now, setNow] = useState(Date.now());
  let [draft, setDraft] = useState("");
  let isTouch = typeof window !== "undefined" && !!window.matchMedia?.("(hover: none) and (pointer: coarse)").matches;
  let [busy, setBusy] = useState(false);
  let [err, setErr] = useState("");
  let [editing, setEditing] = useState(null); // { id, body }
  let [confirmDel, setConfirmDel] = useState(null);
  useEffect(() => {
    currentUserId().then(setMe);
    let iv = setInterval(() => setNow(Date.now()), 30000);
    return () => clearInterval(iv);
  }, []);
  useEffect(() => {
    setDraft("");
    setErr("");
    setEditing(null);
    atBottom.current = true;
  }, [testCaseId]);
  useLayoutEffect(() => {
    let el = listRef.current;
    if (el && atBottom.current) el.scrollTop = el.scrollHeight;
  }, [d.messages, d.loading]);
  // The list changes size when the column becomes a panel or a sheet: stay at the newest message.
  useEffect(() => {
    let el = listRef.current;
    if (!el || typeof ResizeObserver === "undefined") return;
    let ro = new ResizeObserver(() => {
      if (atBottom.current) el.scrollTop = el.scrollHeight;
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  // The thread on screen, and every new message while it's on screen, counts as read.
  let count = d.messages.length;
  useEffect(() => {
    if (!active || d.loading || !session?.id || !myName) return;
    supabase.rpc("discussion_mark_read", { sid: session.id, tcid: testCaseId, reader: myName, reader_role: myRole }).then(() => onSeen(testCaseId), () => {});
  }, [active, d.loading, count, testCaseId]);
  let people = sessionPeople(session);
  let draftErr = validateBody(draft);
  let send = async () => {
    if (busy || draftErr) return;
    setBusy(true);
    setErr("");
    try {
      atBottom.current = true;
      await d.post({ body: draft, myName, myRole, aboutTester, people });
      setDraft("");
    } catch (e) {
      setErr(e.message);
    }
    setBusy(false);
  };
  let saveEdit = async () => {
    let bad = validateBody(editing.body);
    if (bad) return setErr(bad);
    try {
      await d.edit(editing.id, editing.body);
      setEditing(null);
      setErr("");
    } catch (e) {
      setErr(e.message);
    }
  };
  let roleLabel = (r) => (r === "dev" ? "Developer" : "Tester");
  return (
    <div className="flex flex-col h-full min-h-0">
      <div className="flex-shrink-0 flex items-center gap-2 px-4 py-2.5 border-b border-gray-800">
        <div className="flex-1 min-w-0">
          <div className="text-sm font-semibold text-gray-100">
            Discussion
          </div>
        </div>
        {actions}
      </div>
      <div ref={listRef} onScroll={onListScroll} className="flex-1 min-h-0 overflow-y-auto px-4 pt-3 pb-10 flex flex-col">
        {d.error && <div className="text-xs text-red-300">{d.error}</div>}
        {d.loading && <div className="text-sm text-gray-500">Loading…</div>}
        {!d.loading && d.messages.length === 0 && <div className="text-sm text-gray-500">Nothing on this test yet. Ask a question or share what you’re seeing.</div>}
        {d.messages.map((m, idx) => {
          let start = startsGroup(d.messages[idx - 1], m);
          if (m.kind === "system")
            return (
              <div key={m.id} className={`text-[11px] text-gray-500 ${idx ? "mt-3" : ""}`}>
                {systemLineText(m)} · {timeAgo(m.created_at)}
              </div>
            );
          let mayEdit = canEdit(m, me, now);
          let mayDelete = canDelete(m, me);
          let tools = editing?.id !== m.id && (mayEdit || mayDelete) && (
            <div
              className={
                isTouch
                  ? "mt-0.5 flex gap-3 text-[11px] text-gray-500"
                  : "absolute -top-2.5 right-1 flex gap-2 px-1.5 py-0.5 text-[11px] text-gray-400 bg-gray-800 border border-gray-700 rounded-sm opacity-0 group-hover:opacity-100 focus-within:opacity-100 transition-opacity"
              }
            >
              {mayEdit && (
                <button className="hover:text-gray-100" onClick={() => setEditing({ id: m.id, body: m.body })}>
                  Edit
                </button>
              )}
              {mayEdit && mayDelete && <span aria-hidden="true" className="self-stretch w-px bg-gray-700" />}
              {mayDelete && (
                <button className="hover:text-red-300" onClick={() => setConfirmDel(m.id)}>
                  Delete
                </button>
              )}
            </div>
          );
          return (
            <div key={m.id} className={`group relative -mx-2 px-2 py-0.5 rounded-sm hover:bg-gray-800/40 ${start ? (idx ? "mt-3" : "") : ""}`}>
              <div className="flex gap-2">
              <div className="w-6 flex-shrink-0">{start && <span className="block pt-0.5"><Avatar name={m.author_name} role={m.author_role} size={24} /></span>}</div>
              <div className="min-w-0 flex-1">
              {start && (
                <div className="flex items-baseline gap-1.5 flex-wrap text-[11px] text-gray-500">
                  <span className="text-[13px] font-semibold text-gray-100">{m.author_name}</span>
                  <span className={m.author_role === "dev" ? "text-dev-300" : ""}>{roleLabel(m.author_role)}</span>
                  <span aria-hidden="true">·</span>
                  <span className="whitespace-nowrap">{timeAgo(m.created_at)}</span>
                </div>
              )}
              {m.deleted_at ? (
                <div className="text-sm italic text-gray-500">Message deleted</div>
              ) : editing?.id === m.id ? (
                <div className="mt-1">
                  <MentionTextarea
                    value={editing.body}
                    onChange={(ev) => setEditing({ ...editing, body: ev.target.value })}
                    rows={3}
                    allowFigures={false}
                    className="w-full px-3 py-2 bg-gray-950 border border-gray-700 text-gray-100 rounded-sm text-base sm:text-sm focus:outline-none focus:border-gray-500"
                  />
                  <div className="mt-1 flex gap-2 text-xs">
                    <button className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-500 text-gray-950 rounded-sm" onClick={saveEdit}>
                      Save
                    </button>
                    <button className="px-2.5 py-1 border border-gray-700 text-gray-300 rounded-sm" onClick={() => setEditing(null)}>
                      Cancel
                    </button>
                  </div>
                </div>
              ) : (
                <div className="text-sm text-gray-100 whitespace-pre-wrap break-words" title={start ? undefined : timeAgo(m.created_at)}>
                  <MentionText text={m.body} />
                  {m.edited_at && <span className="ml-1 text-[11px] text-gray-500">(edited)</span>}
                </div>
              )}
              {tools}
              </div>
              </div>
            </div>
          );
        })}
      </div>
      <div className="relative flex-shrink-0 px-4 pb-4 pt-1 bg-gray-900">
        {/* Messages fade out as they scroll under the message box. */}
        <div aria-hidden="true" className="pointer-events-none absolute left-0 right-0 bottom-full h-10 bg-gradient-to-t from-gray-900 to-transparent" />
        <div className="relative">
        <MentionTextarea
          value={draft}
          onChange={(ev) => {
            setDraft(ev.target.value);
            setErr("");
          }}
          onKeyDown={(ev) => {
            let what = composerKey({ key: ev.key, meta: ev.metaKey, ctrl: ev.ctrlKey, shift: ev.shiftKey, composing: ev.nativeEvent.isComposing, keyCode: ev.nativeEvent.keyCode, touch: isTouch });
            if (what === "send") {
              ev.preventDefault();
              send();
            } else if (what === "newline") {
              ev.preventDefault();
              let el = ev.target;
              el.setRangeText("\n", el.selectionStart, el.selectionEnd, "end");
              setDraft(el.value);
              setErr("");
            }
          }}
          rows={2}
          allowFigures={false}
          placeholder="Write a message. Type @ to ping someone."
          className="block w-full pl-3 pr-11 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-sm resize-none focus:outline-none focus:border-gray-600"
        />
        <button
          onClick={send}
          disabled={busy || !!draftErr || !draft.trim()}
          aria-label={busy ? "Sending" : "Send"}
          title="Send"
          className={`absolute right-1.5 bottom-1.5 inline-flex items-center justify-center w-8 h-8 rounded-sm transition-colors ${draft.trim() && !busy && !draftErr ? "text-gray-100 hover:bg-gray-800" : "text-gray-600 cursor-default"}`}
        >
          <Send className={`w-[18px] h-[18px] ${busy ? "animate-pulse" : ""}`} />
        </button>
        </div>
        {draft.length > 4000 && <div className="mt-1 text-[11px] text-red-300">{draftErr}</div>}
        {err && <div className="mt-1 text-xs text-red-300">{err}</div>}
      </div>
      {confirmDel && (
        <ConfirmDialog
          title="Delete this message?"
          message="It’s removed for everyone. A “Message deleted” line stays in its place."
          confirmLabel="Delete"
          danger
          onConfirm={async () => {
            let id = confirmDel;
            setConfirmDel(null);
            try {
              await d.remove(id);
            } catch (e) {
              setErr(e.message);
            }
          }}
          onCancel={() => setConfirmDel(null)}
        />
      )}
    </div>
  );
}
// A short pop-up when someone else writes on a test that isn't on screen (Options can turn it off).
// Messages that arrive while it shows are grouped into it, and its 6-second timer restarts.
var discussionPopupsOn = () => {
  try {
    return localStorage.getItem(POPUP_PREF_KEY) !== "off";
  } catch {
    return true;
  }
};
function useDiscussionPopups({ sessionId, testCases, currentTestId, chatVisible }) {
  let [popup, setPopup] = useState(null);
  let queue = useRef([]);
  let timer = useRef(null);
  let ctx = useRef({});
  ctx.current = { testCases, currentTestId, chatVisible };
  let dismiss = useCallback(() => {
    clearTimeout(timer.current);
    queue.current = [];
    setPopup(null);
  }, []);
  useEffect(() => {
    if (!sessionId) return;
    let me = null;
    currentUserId().then((id) => (me = id));
    let ch = supabase
      .channel(`discussion-popups-${sessionId}-${Math.random().toString(36).slice(2)}`)
      .on("postgres_changes", { event: "INSERT", schema: "public", table: "test_case_messages", filter: `session_id=eq.${sessionId}` }, (ev) => {
        let m = ev.new;
        let c = ctx.current;
        if (!shouldPopup(m, { myUserId: me, currentTestId: c.currentTestId, chatVisible: c.chatVisible, enabled: discussionPopupsOn() })) return;
        queue.current = [...queue.current, m];
        let labelOf = (id) => (c.testCases || []).find((tc) => tc.id === id)?.test_id || "another test";
        setPopup({ text: popupText(queue.current, labelOf), testCaseId: m.test_case_id });
        clearTimeout(timer.current);
        timer.current = setTimeout(dismiss, 6000);
      })
      .subscribe();
    return () => {
      clearTimeout(timer.current);
      supabase.removeChannel(ch);
    };
  }, [sessionId, dismiss]);
  return { popup, dismiss };
}
function DiscussionPopup({ popup, onOpen, onDismiss, spot = "center", phone = false }) {
  if (!popup) return null;
  let where =
    spot === "top" ? "top-3 left-1/2 -translate-x-1/2" : spot === "left" ? "left-4 bottom-16 !max-w-[min(24rem,calc(100vw-540px))]" : `left-1/2 -translate-x-1/2 ${phone ? "bottom-24" : "bottom-16"}`;
  return (
    <div
      role="status"
      className={`fixed z-40 ${where} w-max max-w-[min(24rem,calc(100vw-32px))] pl-3 pr-1.5 py-1.5 text-xs rounded-sm border border-gray-700 bg-gray-900 text-gray-100 shadow-2xl flex items-center gap-2`}
    >
      <MessageSquare className="w-4 h-4 text-gray-400 flex-shrink-0" />
      <span className="min-w-0 truncate">{popup.text}</span>
      <button onClick={onOpen} className="flex-shrink-0 px-2 py-1 rounded-sm font-medium text-emerald-300 hover:bg-gray-800">
        Open
      </button>
      <button onClick={onDismiss} className="flex-shrink-0 p-1 text-gray-500 hover:text-gray-200" aria-label="Dismiss">
        <X className="w-3.5 h-3.5" />
      </button>
    </div>
  );
}
// Holds the one discussion thread of a portal. The same element is a column beside the test
// (wide screens) or a slide-out panel / phone sheet, so a half-typed message survives a resize.
function ChatDock({ mode, open, onClose, children }) {
  let panel = mode === "panel";
  useEffect(() => {
    if (!panel || !open) return;
    let k = (ev) => ev.key === "Escape" && onClose();
    window.addEventListener("keydown", k);
    return () => window.removeEventListener("keydown", k);
  }, [panel, open, onClose]);
  let cls = panel
    ? `fixed z-40 bottom-0 right-0 sm:top-0 sm:right-11 w-full sm:w-[28rem] max-sm:h-[88dvh] max-sm:rounded-t-[6px] max-sm:border-t max-sm:border-l-0 flex flex-col bg-gray-900 border-l border-gray-700 shadow-2xl transition-transform duration-300 ease-out ${open ? "translate-x-0" : "max-sm:translate-y-[105%] sm:translate-x-[calc(100%+120px)] pointer-events-none"}`
    : "w-[320px] flex-shrink-0 min-h-0 flex flex-col bg-gray-900 border-l border-gray-800";
  return (
    <aside className={cls} aria-label="Discussion" aria-hidden={panel && !open ? true : undefined} inert={panel && !open ? "" : undefined}>
      {children}
    </aside>
  );
}
// Buttons in the thread's header: Hide (column), or Show as column (wide screens) and Close (panel).
function ChatDockActions({ mode, wide, onHide, onPin, onClose }) {
  let btn = "p-1 text-gray-500 hover:text-gray-200 rounded-sm";
  if (mode === "column")
    return (
      <button className={btn} onClick={onHide} title="Hide discussion" aria-label="Hide discussion">
        <PanelRightClose className="w-4 h-4" />
      </button>
    );
  return (
    <div className="flex items-center gap-0.5">
      {wide && (
        <button className={btn} onClick={onPin} title="Show as column" aria-label="Show as column">
          <Pin className="w-4 h-4" />
        </button>
      )}
      <button className={btn} onClick={onClose} title="Close (Esc)" aria-label="Close discussion">
        <X className="w-4 h-4" />
      </button>
    </div>
  );
}
// Column or panel, and whether the panel is open; the "hide" choice is remembered in this browser.
function useChatLayout(isPhone) {
  let wide = !useIsMobile(CHAT_MIN_WIDTH);
  let [hidden, setHidden] = useState(() => {
    try {
      return localStorage.getItem(CHAT_HIDDEN_KEY) === "1";
    } catch {
      return false;
    }
  });
  let [open, setOpen] = useState(false);
  let mode = chatMode({ phone: isPhone, wide, hidden });
  let setHide = (h) => {
    setHidden(h);
    setOpen(false);
    try {
      h ? localStorage.setItem(CHAT_HIDDEN_KEY, "1") : localStorage.removeItem(CHAT_HIDDEN_KEY);
    } catch {}
  };
  let close = useCallback(() => setOpen(false), []);
  return {
    mode,
    wide,
    open,
    setOpen,
    close,
    visible: mode === "column" || open,
    actions: <ChatDockActions mode={mode} wide={wide && !isPhone} onHide={() => setHide(true)} onPin={() => setHide(false)} onClose={close} />,
  };
}
// "N new" badges: unread discussion messages per test for this person (discussion_unread in the database).
function useDiscussionUnread(sessionId, myName, myRole) {
  let [unread, setUnread] = useState({});
  useEffect(() => {
    if (!sessionId || !myName) return;
    let gone = false;
    let timer = null;
    let load = () =>
      supabase.rpc("discussion_unread", { sid: sessionId, reader: myName, reader_role: myRole }).then(({ data, error }) => {
        if (!gone && !error) setUnread(unreadMap(data));
      });
    load();
    let later = () => {
      clearTimeout(timer);
      timer = setTimeout(load, 400);
    };
    let ch = supabase
      .channel(`discussion-unread-${sessionId}-${Math.random().toString(36).slice(2)}`)
      .on("postgres_changes", { event: "*", schema: "public", table: "test_case_messages", filter: `session_id=eq.${sessionId}` }, later)
      .subscribe();
    return () => {
      gone = true;
      clearTimeout(timer);
      supabase.removeChannel(ch);
    };
  }, [sessionId, myName, myRole]);
  let seen = (testCaseId) => setUnread((u) => (u[testCaseId] ? { ...u, [testCaseId]: 0 } : u));
  return { unread, seen };
}
function TesterTestDetail({
  testCase: e,
  finding: t,
  readOnly: ro = false,
  viewName: vn = "",
  onBackToMine: backToMine,
  devMarks: a,
  isSaving: r,
  isUploading: o,
  screenshotErrors: s,
  onChange: l,
  onAddScreenshots: i,
  onRemoveScreenshot: u,
  onDismissScreenshotError: d,
  devStepNotes: dsn = [],
  phone = false,
}) {
  let c = e;
  let p = t || {
    status: "Not Tested",
    tested_by: "",
    notes: "",
    other_observations: "",
    bug_severity: "",
    step_checks: {},
    step_notes: {},
    recordings: [],
  };
  let [h, b] = useState("");
  useEffect(() => {
    b("");
  }, [c.id]);
  let [_, S] = useState(null);
  useEffect(() => {
    S(null);
  }, [c.id]);
  let [I, x] = useState(null);
  useEffect(() => {
    x(null);
  }, [c.id]);
  let g = (a || [])
    .filter((f) => (f.note && f.note.trim()) || f.status)
    .sort((f, w) => new Date(f.done_at) - new Date(w.done_at));
  let v = isFailureStatus(p.status);
  let k = (f) => {
    let w = (p.step_checks || {})[f];
    let T = {
      ...(p.step_checks || {}),
    };
    let ee = String(f).startsWith("exp-");
    // Same order for steps and expected-result items: good → unsure / needs review → not met / unable → clear.
    if (w === "done") {
      T[f] = ee ? "unsure" : "review";
    } else if (w === "review" || w === "unsure") {
      T[f] = "blocked";
    } else if (w === "blocked") {
      delete T[f];
    } else {
      T[f] = "done";
    }
    l({
      step_checks: T,
    });
  };
  let C = (f, w) => {
    let T = {
      ...(p.step_notes || {}),
    };
    if (w === "" || w == null) {
      delete T[f];
    } else {
      T[f] = w;
    }
    l({
      step_notes: T,
    });
  };
  let m = () => {
    let f = h.trim();
    if (f) {
      l({
        recordings: [
          ...(p.recordings || []),
          {
            url: f,
          },
        ],
      });
      b("");
    }
  };
  let cur = p.status || "Not Tested";
  // Keep annotated copies in step with the annotations (own tab only). Waits until the tester pauses,
  // then saves a flattened copy of each screenshot whose drawings changed; older screenshots get theirs
  // the first time this runs for them.
  let shotsRef = useRef(p.screenshots || []);
  shotsRef.current = p.screenshots || [];
  let bakeTimer = useRef(null);
  let bakeBusy = useRef(false);
  let needsBake = (sh) => sh?.path && ((sh.annotations || []).length ? !annotatedCopyFresh(sh) : !!sh.annotated_url);
  let runBake = async () => {
    if (bakeBusy.current) return;
    bakeBusy.current = true;
    try {
      for (let guard = 0; guard < 20; guard++) {
        let list = shotsRef.current;
        let idx = list.findIndex(needsBake);
        if (idx < 0) break;
        let sh = list[idx];
        let patch;
        if ((sh.annotations || []).length) {
          patch = await bakeAnnotatedShot(sh);
        } else {
          patch = { annotated_url: null, annotated_path: null, annotated_for: null };
        }
        if (sh.annotated_path) supabase.storage.from("screenshots").remove([sh.annotated_path]).catch(() => {});
        // Re-read the latest list, and only apply if the drawings didn't change while saving.
        let now = shotsRef.current;
        let j = now.findIndex((z) => z.path === sh.path);
        if (j < 0) continue;
        if (annotationsKey(now[j].annotations) !== annotationsKey(sh.annotations)) continue;
        let next = now.map((z, k) => (k === j ? { ...z, ...patch } : z));
        shotsRef.current = next;
        l({ screenshots: next });
      }
    } catch (err) {
      console.warn("Saving the annotated screenshot copy failed:", err);
    } finally {
      bakeBusy.current = false;
    }
  };
  useEffect(() => {
    if (ro || !(p.screenshots || []).some(needsBake)) return;
    clearTimeout(bakeTimer.current);
    bakeTimer.current = setTimeout(runBake, 1500);
    return () => clearTimeout(bakeTimer.current);
  }, [ro, annotationsKey((p.screenshots || []).map((z) => [z.path, z.annotations, z.annotated_for, !!z.annotated_url]))]);
  // A dev's fix that's live on the test site and newer than this tab's last edit.
  let rr = (a || [])
    .filter((f) => isRetestReady(f))
    .sort((f, w) => new Date(w.done_at) - new Date(f.done_at))[0];
  let needsRetest = !!rr && (!p.updated_at || new Date(rr.done_at) > new Date(p.updated_at));
  let pendingFix = !needsRetest && (a || []).find((f) => isNotMerged(f));
  let devNotes = g.filter((f) => !(needsRetest && f === rr));
  // P / F / B / R set the status (not while typing or with a dialog open).
  useEffect(() => {
    if (ro) return;
    let h2 = (ev) => {
      if (ev.metaKey || ev.ctrlKey || ev.altKey || ev.defaultPrevented) return;
      if (isTypingTarget(ev.target) || I !== null || anyModalOpen()) return;
      let k2 = String(ev.key || "").toLowerCase();
      let st = Object.keys(STATUS_UI).find((z) => STATUS_UI[z].key.toLowerCase() === k2);
      if (!st) return;
      ev.preventDefault();
      if (cur !== st) l({ status: st });
    };
    window.addEventListener("keydown", h2);
    return () => window.removeEventListener("keydown", h2);
  }, [ro, cur, I, l]);
  let statusControls = ro ? (
    <StatusPill status={cur} />
  ) : (
    <div className="flex items-center gap-1 flex-wrap sm:justify-end" role="group" aria-label="Status">
      {Object.keys(STATUS_UI).map((st) => {
        let ui = STATUS_UI[st];
        let on = cur === st;
        let Icon = ui.icon;
        let label = getTesterStatus(st).label;
        return (
          <button
            key={st}
            onClick={() => !on && l({ status: st })}
            aria-pressed={on}
            title={on ? "Current status" : `Mark as ${label} (${ui.key})`}
            className={`inline-flex items-center gap-1.5 h-8 px-2.5 border rounded-sm text-[13px] transition-colors ${on ? `${ui.on} font-medium` : "border-gray-700 text-gray-300 hover:bg-gray-800 hover:text-gray-100"}`}
          >
            <Icon className={`w-4 h-4 ${on ? "" : ui.ic}`} />
            {label}
          </button>
        );
      })}
      {cur !== "Not Tested" && (
        <button
          onClick={() => l({ status: "Not Tested" })}
          className="h-8 px-2 text-[13px] text-gray-500 hover:text-gray-200"
          title="Set back to Not run"
        >
          Clear
        </button>
      )}
    </div>
  );
  let shots = p.screenshots || [];
  let recs = p.recordings || [];
  let evidenceCount = shots.length + recs.length;
  let sev = getSeverity(p.bug_severity);
  let inputCls =
    "w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-sm focus:outline-none focus:border-gray-600 resize-y";
  let headerMeta = (
            <Fragment>
              {p.updated_at && cur !== "Not Tested" ? (
                <span title={new Date(p.updated_at).toLocaleString()}>
                  Last edit{p.updated_by ? ` by ${p.updated_by}` : ""} · {timeAgo(p.updated_at)}
                </span>
              ) : (
                <span>Not edited yet</span>
              )}
              {!ro && <SaveIndicator saving={!!r} />}
            </Fragment>
  );
  let headerMenu = (
                <TestOptionsMenu
                  tc={c}
                  clearLabel="Clear my entry for this test"
                  clearTitle="Clear your entry for this test?"
                  clearMessage="Your status, severity, notes, step ticks, screenshots and recordings for this test will be removed. Other testers’ results aren’t affected."
                  onClear={
                    ro
                      ? null
                      : () => {
                          // Delete this entry's screenshot files (and annotated copies) so nothing is left behind in storage.
                          let paths = (p.screenshots || []).flatMap((z) => [z.path, z.annotated_path]).filter(Boolean);
                          if (paths.length) supabase.storage.from("screenshots").remove(paths).catch(() => {});
                          l({
                            status: "Not Tested",
                            bug_severity: "",
                            notes: "",
                            other_observations: "",
                            step_checks: {},
                            step_notes: {},
                            recordings: [],
                            screenshots: [],
                          });
                        }
                  }
                />
  );
  return (
    <FigureContext.Provider value={{ shots: p.screenshots || [], open: (f) => x(f) }}>
      <div className="flex-1 min-h-0 flex flex-col">
        {!phone && (
          <DetailHeader
            tc={c}
            meta={headerMeta}
            right={
              <HeaderRight menu={headerMenu}>
              {statusControls}
              </HeaderRight>
            }
          />
        )}
        {ro && (
          <div className="flex-shrink-0 flex flex-wrap items-center gap-x-2.5 gap-y-1.5 px-4 sm:px-6 py-2 bg-gray-100 text-gray-950 text-sm">
            <Lock className="w-4 h-4 flex-shrink-0" />
            <span className="flex-1 min-w-0">
              You’re viewing <span className="font-semibold">{vn}</span>’s results. They’re read-only.
            </span>
            {backToMine && (
              <button
                onClick={backToMine}
                className="flex-shrink-0 h-7 px-3 rounded-sm bg-gray-950 text-gray-100 text-[13px] font-medium hover:bg-gray-800"
              >
                Back to my tab
              </button>
            )}
          </div>
        )}
        <div className="flex-1 overflow-y-auto">
          {/* Extra bottom space so the floating Pings / Read me / Sample files buttons never cover the last section. */}
          <div className={`max-w-[1180px] ${phone ? "px-4 pt-4 pb-8" : "pl-4 sm:pl-6 pr-16 sm:pr-6 pt-6 pb-24"}`}>
            {phone && <PhoneTitle tc={c} meta={headerMeta} menu={headerMenu} />}
            {sheetUpdateUnseen(c, p) && (
              <div className="mb-4">
                <Callout tone="info" icon={AlertTriangle}>
                  Steps updated from the sheet on {new Date(c.content_updated_at).toLocaleDateString()}. Ticks on reworded
                  lines were cleared, so please re-check them. This note goes away once you make a change.
                </Callout>
              </div>
            )}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-7">
              <TestDefinitionColumn c={c} p={p} ro={ro} onToggleStep={k} onStepNote={C} devNotes={dsn} />
              <div className="flex flex-col gap-5 min-w-0">
                {needsRetest && (
                  <Callout tone="retest" icon={RefreshCw} title={`Fixed by ${rr.developer_name} · ${timeAgo(rr.done_at)}, ready to retest`}>
                    {rr.note && rr.note.trim() && (
                      <div className="mt-0.5 text-[13px] whitespace-pre-wrap opacity-90">
                        {normalizePath(rr.note)}
                      </div>
                    )}
                    <div className="mt-1 text-xs opacity-80">
                      {ro ? "Waiting for this tester to retest." : "Set a new status once you’ve retested."}
                    </div>
                  </Callout>
                )}
                {pendingFix && (
                  <Callout tone="info" icon={Clock} title={`Fixed by ${pendingFix.developer_name}, not on the test site yet`}>
                    <div className="text-xs opacity-80">No need to retest for now.</div>
                  </Callout>
                )}
                {devNotes.length > 0 && (
                  <div>
                    <SectionLabel>
                      Developer notes <span className="text-gray-500">{devNotes.length}</span>
                    </SectionLabel>
                    <div className="flex flex-col gap-1.5">
                      {devNotes.map((f) => (
                        <DevMarkCard mark={f} key={f.developer_name} forTester />
                      ))}
                    </div>
                  </div>
                )}
                {(v || sev) && (
                  <div>
                    <SectionLabel>Severity</SectionLabel>
                    <div className="flex flex-wrap gap-1.5">
                      {SEVERITIES.map((f) => {
                        let w = sev?.value === f.value;
                        return (
                          <button
                            onClick={() => l({ bug_severity: w ? "" : f.value })}
                            disabled={ro}
                            aria-pressed={w}
                            title={ro ? f.description : w ? "Click to clear" : f.description}
                            className={`h-8 px-2.5 text-[13px] border rounded-sm transition-colors ${w ? "bg-gray-700 border-gray-500 text-gray-100 font-medium" : `border-gray-700 text-gray-400 ${ro ? "opacity-40" : "hover:text-gray-100 hover:bg-gray-800"}`}`}
                            key={f.value}
                          >
                            {f.value}
                          </button>
                        );
                      })}
                    </div>
                    {sev && (
                      <div className="mt-1.5 text-xs text-gray-400">
                        <span className="text-gray-200 font-medium">{sev.value}</span> ={" "}
                        {sev.description.replace(/^./, (f) => f.toLowerCase())}
                      </div>
                    )}
                  </div>
                )}
                <div>
                  <SectionLabel hint={ro ? null : "@ to ping someone · # to link a screenshot"}>Tester notes</SectionLabel>
                  <MentionTextarea
                    value={p.notes || ""}
                    onChange={(f) => l({ notes: prettyArrows(f.target.value) })}
                    rows={4}
                    readOnly={ro}
                    placeholder={
                      ro
                        ? "No notes"
                        : "Type @ to ping someone, # to link a screenshot."
                    }
                    className={inputCls}
                  />
                </div>
                {/* Older results may still have text in the separate Other observations field. */}
                {(p.other_observations || "").trim() && (
                  <div>
                    <SectionLabel hint="from the earlier layout">Other observations</SectionLabel>
                    <MentionTextarea
                      value={p.other_observations || ""}
                      onChange={(f) => l({ other_observations: prettyArrows(f.target.value) })}
                      rows={2}
                      readOnly={ro}
                      className={inputCls}
                    />
                  </div>
                )}
                <div>
                  <SectionLabel>
                    Evidence {evidenceCount > 0 && <span className="text-gray-500">{evidenceCount}</span>}
                  </SectionLabel>
                  {ro ? (
                    evidenceCount === 0 && (
                      <div className="px-3 py-2 border border-gray-800 rounded-sm text-sm text-gray-500">No screenshots or recordings</div>
                    )
                  ) : (
                    <ScreenshotDropzone disabled={!!o} isUploading={!!o} onFiles={(f) => i && i(f)} />
                  )}
                  {s && s.length > 0 && (
                    <div className="mt-2">
                      <Callout tone="bad" icon={CircleAlert} title={`Couldn’t upload ${s.length === 1 ? "this file" : `${s.length} files`}`}>
                        <div className="flex items-start gap-2">
                          <div className="flex-1 min-w-0 text-xs space-y-0.5">
                            {s.map((f, w) => (
                              <div className="break-words" key={w}>
                                {f}
                              </div>
                            ))}
                          </div>
                          <button onClick={() => d && d()} className="flex-shrink-0 opacity-70 hover:opacity-100" title="Dismiss">
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </Callout>
                    </div>
                  )}
                  {shots.length > 0 && (
                    <div className="grid grid-cols-2 sm:grid-cols-3 gap-2 mt-2">
                      {shots.map((f, w) => (
                        <ScreenshotThumb
                          shot={f}
                          idx={w}
                          onRemove={ro ? null : () => u && u(w)}
                          onOpen={(T) => x(T)}
                          key={f.path || f.url || w}
                        />
                      ))}
                    </div>
                  )}
                  {!ro && (
                    <div className="mt-2 flex gap-1.5">
                      <input
                        type="url"
                        value={h}
                        onChange={(f) => b(f.target.value)}
                        onKeyDown={(f) => {
                          if (f.key === "Enter") {
                            f.preventDefault();
                            m();
                          }
                        }}
                        placeholder="Paste a Google Drive, Loom or YouTube link"
                        className="flex-1 min-w-0 h-8 px-2.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-[13px] focus:outline-none focus:border-gray-600"
                      />
                      <button
                        onClick={m}
                        disabled={!h.trim()}
                        className="h-8 px-3 border border-gray-700 text-[13px] text-gray-100 rounded-sm hover:bg-gray-800 disabled:text-gray-600 disabled:hover:bg-transparent"
                      >
                        Add
                      </button>
                    </div>
                  )}
                  {!ro && (
                    <div className="mt-1.5 text-xs text-gray-500 leading-relaxed">
                      Upload your recording to Google Drive, set sharing to{" "}
                      <span className="font-medium text-gray-300">“Anyone with the link”</span>, then paste the share link here.
                      Loom, YouTube and Vimeo links also work.
                    </div>
                  )}
                  <RecordingList
                    recordings={recs}
                    onPlay={(w) => S({ recordings: recs, startIdx: w })}
                    onRemove={ro ? null : (w) => l({ recordings: recs.filter((j2, M2) => M2 !== w) })}
                  />
                </div>
              </div>
            </div>
          </div>
        </div>
        {phone && !ro && (
          <PhoneActionBar
            options={Object.keys(STATUS_UI).map((st) => ({
              key: st,
              label: st === "Needs Review" ? "Review" : getTesterStatus(st).label,
              icon: STATUS_UI[st].icon,
              ic: STATUS_UI[st].ic,
              onCls: STATUS_UI[st].on,
              on: cur === st,
              onClick: () => l({ status: cur === st ? "Not Tested" : st }),
            }))}
          />
        )}
        {_ && <RecordingPlayer recordings={_.recordings} startIdx={_.startIdx} onClose={() => S(null)} />}
        {I !== null && (p.screenshots || []).length > 0 && (
          <ScreenshotLightbox
            screenshots={p.screenshots || []}
            startIdx={I}
            onClose={() => x(null)}
            editable={!ro}
            onAnnotationsChange={(f, w) => {
              let A = (p.screenshots || []).map((j, M) =>
                M === f
                  ? {
                      ...j,
                      annotations: w,
                    }
                  : j,
              );
              l({
                screenshots: A,
              });
            }}
          />
        )}
      </div>
    </FigureContext.Provider>
  );
}
// Expected results written as "✓ ..." lines become a checklist. Each item's tick is saved in
// the finding's step_checks under keys "exp-0", "exp-1"… (no database change needed).
var CHECK_LINE = /^\s*(?:✓|✔|☑|☐|\[\s?[xX✓]?\s?\])\s*/;
var parseExpectedChecklist = (e) => {
  if (!e || typeof e != "string") return null;
  let t = e.split(/\n/);
  if (!t.some((o) => CHECK_LINE.test(o))) return null;
  let a = [];
  let r = [];
  for (let o of t) {
    if (CHECK_LINE.test(o)) {
      a.push(o.replace(CHECK_LINE, "").trim());
    } else if (o.trim()) {
      if (a.length > 0) a[a.length - 1] += `\n${o.trim()}`;
      else r.push(o.trim());
    }
  }
  return { intro: r.join("\n"), items: a.filter(Boolean) };
};
var expectedCheckKey = (e) => `exp-${e}`;
// Expected result. A checklist ("✓ …" lines) uses the same rows, checkbox and colours as the steps:
// tick once = met, twice = unsure, three times = not met. Plain text shows like the other detail fields.
var EXPECTED_LABELS = { done: "Met", review: "Unsure", blocked: "Not met" };
function ExpectedResultChecklist({ value: e, checks: t, onToggle: a, notes: nt, onNote: on, checkLeft = false }) {
  let r = parseExpectedChecklist(e);
  if (!r) {
    return <DetailField label="Expected result" value={e} />;
  }
  let o = t || {};
  let met = r.items.filter((x, d) => o[expectedCheckKey(d)] === "done").length;
  let notMet = r.items.filter((x, d) => o[expectedCheckKey(d)] === "blocked").length;
  let unsure = r.items.filter((x, d) => o[expectedCheckKey(d)] === "unsure").length;
  let hint = `${met} of ${r.items.length} met${notMet ? ` · ${notMet} not met` : ""}${unsure ? ` · ${unsure} unsure` : ""}`;
  return (
    <div>
      <SectionLabel hint={hint}>Expected result</SectionLabel>
      {r.intro && <div className="mb-1.5 text-sm text-gray-200 whitespace-pre-wrap">{normalizePath(r.intro)}</div>}
      <div className="flex flex-col gap-1.5">
        {r.items.map((item, d) => {
          let k = expectedCheckKey(d);
          let st = o[k] === "unsure" ? "review" : o[k];
          return (
            <StepRow
              key={d}
              idx={d}
              step={item}
              state={st}
              note={(nt || {})[k]}
              onToggle={a ? () => a(d) : null}
              onNote={on ? (w) => on(k, w) : null}
              checkLeft={checkLeft}
              labels={EXPECTED_LABELS}
              marker="•"
            />
          );
        })}
      </div>
    </div>
  );
}
function DetailField({ label: e, value: t, highlight: a }) {
  return (
    <div>
      <SectionLabel>{e}</SectionLabel>
      <div className={`text-sm whitespace-pre-wrap ${a ? "bg-gray-800/60 px-3 py-2.5 rounded-sm text-gray-100" : "text-gray-200"}`}>
        {normalizePath(t)}
      </div>
    </div>
  );
}
function StepRow({ idx: e, step: t, state: a, note: r, onToggle: o, onNote: s, checkLeft: cl = false, devNotes = [], myDevName = null, onDevNote = null, labels = null, marker = null }) {
  let L = labels || { done: "Done", review: "Works but needs review", blocked: "Unable to proceed" };
  let [l, i] = useState(false);
  let [devOpen, setDevOpen] = useState(false);
  let myDev = onDevNote ? (devNotes.find((n) => n.developer_name === myDevName) || {}).note || "" : "";
  let otherDev = onDevNote ? devNotes.filter((n) => n.developer_name !== myDevName) : devNotes;
  let u = a === "done";
  let d = a === "blocked";
  let v = a === "review";
  let c = u ? `Mark as ${L.review.toLowerCase()}` : v ? `Mark as ${L.blocked.toLowerCase()}` : d ? "Clear check" : `Mark as ${L.done.toLowerCase()}`;
  let roLabel = u ? L.done : v ? L.review : d ? L.blocked : "Not checked";
  let box = (
    <span
      className={`w-5 h-5 rounded-sm border-2 flex items-center justify-center transition-colors ${u ? "bg-green-600 border-green-600" : v ? "bg-yellow-500 border-yellow-500" : d ? "bg-red-500 border-red-500" : o ? "border-gray-600 group-hover:border-gray-400" : "border-gray-700"}`}
    >
      {(u || v) && <Check className="w-3.5 h-3.5 text-white" strokeWidth={3} />}
      {d && <X className="w-3.5 h-3.5 text-white" strokeWidth={3} />}
    </span>
  );
  return (
    <div
      className={`border rounded-sm ${u ? "bg-green-500/10 border-green-500/40" : v ? "bg-yellow-500/10 border-yellow-500/40" : d ? "bg-red-500/10 border-red-500/45" : "bg-gray-900 border-gray-800"}`}
    >
      <div className="flex items-start gap-2.5 px-2.5 py-2">
        {cl && !o && (
          <span className="mt-px flex-shrink-0" title={roLabel}>
            {box}
          </span>
        )}
        <div className="font-mono text-xs text-gray-500 leading-[21px] min-w-[20px] text-right flex-shrink-0">{marker ?? `${e + 1}.`}</div>
        <div className="flex-1 min-w-0">
          <div className="text-sm text-gray-100 leading-[21px]">
            {normalizePath(t)}
            {d && <span className="ml-2 text-[11px] font-semibold text-red-300 whitespace-nowrap">{L.blocked}</span>}
            {v && <span className="ml-2 text-[11px] font-semibold text-yellow-300 whitespace-nowrap">{L.review}</span>}
          </div>
          {!s ? (
            r ? (
              <div className="mt-1.5 px-2 py-1.5 bg-gray-950 border border-gray-800 text-gray-300 rounded-sm text-[13px] whitespace-pre-wrap">
                {normalizePath(r)}
              </div>
            ) : null
          ) : l || r ? (
            <MentionTextarea
              autoFocus={l}
              value={r || ""}
              onChange={(p) => s(prettyArrows(p.target.value))}
              onBlur={() => i(false)}
              rows={1}
              placeholder="Type @ to ping someone, # to link a screenshot."
              className="mt-1.5 w-full px-2 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-[13px] focus:outline-none focus:border-gray-600 resize-y"
            />
          ) : (
            <button onClick={() => i(true)} className="mt-0.5 text-xs text-gray-500 hover:text-gray-200">
              + Add note
            </button>
          )}
          {otherDev.map((n) => (
            <div key={n.developer_name} className="mt-1.5 pl-2.5 py-1 border-l-2 border-gray-500 rounded-none">
              <div className="text-[11px] text-gray-400">{n.developer_name} · developer</div>
              <div className="text-[13px] text-gray-200 whitespace-pre-wrap">{normalizePath(n.note)}</div>
            </div>
          ))}
          {/* Developers reply to a tester's step note; no tester note, no reply box (an existing reply still shows). */}
          {onDevNote &&
            (r || myDev) &&
            (devOpen || myDev ? (
              <div className="mt-1.5">
                <div className="text-[11px] text-gray-400 mb-1">Your reply · visible to testers</div>
                <textarea
                  autoFocus={devOpen && !myDev}
                  value={myDev}
                  onChange={(p) => onDevNote(prettyArrows(p.target.value))}
                  onBlur={() => setDevOpen(false)}
                  rows={1}
                  placeholder="Reply to the tester’s note."
                  className="w-full px-2 py-1.5 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-[13px] focus:outline-none focus:border-gray-600 resize-y"
                />
              </div>
            ) : (
              <button onClick={() => setDevOpen(true)} className="mt-0.5 text-xs text-gray-500 hover:text-gray-200">
                + Reply to this note
              </button>
            ))}
        </div>
        {o && (
          <button onClick={o} title={c} aria-label={`Step ${e + 1}: ${roLabel}. ${c}`} className="group mt-px flex-shrink-0">
            {box}
          </button>
        )}
        {!o && !cl && (
          <span className="mt-px flex-shrink-0" title={roLabel}>
            {box}
          </span>
        )}
      </div>
    </div>
  );
}
function DevEntry({ sessionId: e }) {
  let [t, a] = useState("loading");
  let [r, o] = useState(null);
  let [s, l] = useState(null);
  let [i, u] = useState("");
  let d = useIsMobile();
  let [c, p] = useState(false);
  useEffect(() => {
    if (!e) {
      a("notfound");
      return;
    }
    let I = false;
    (async () => {
      let res;
      try {
        res = await loadPortalEntry(e, "dev", `uat-pro-dev-${e}`, "developers");
      } catch {
        res = { state: "notfound" };
      }
      if (!I) {
        if (res.state === "notfound") {
          a("notfound");
          return;
        }
        o(res.session);
        if (res.state === "ready") l(res.name);
        a(res.state);
      }
    })();
    return () => {
      I = true;
    };
  }, [e]);
  let h = (I) => {
    if (I === r.developer_code) {
      u("");
      a("name");
    } else {
      u("Wrong code. Double-check what your admin sent.");
    }
  };
  let b = (I) => {
    try {
      localStorage.setItem(
        `uat-pro-dev-${e}`,
        JSON.stringify({
          code: devCodeOn(r) ? r.developer_code : null,
          name: I,
        }),
      );
    } catch {}
    l(I);
    a("ready");
  };
  let _ = () => {
    try {
      localStorage.removeItem(`uat-pro-dev-${e}`);
    } catch {}
    navigateTo(window.location.pathname + pickerAddress(e));
  };
  // the portals work on phones, so no "Best on desktop" stop.
  if (false && d && !c) {
    return <DesktopOnlyNotice onContinueAnyway={() => p(true)} />;
  }
  if (t === "loading") {
    return <Notice>Loading session…</Notice>;
  }
  if (t === "notfound") {
    return (
      <Notice variant="error">Session not found. The link may be wrong, or the session was deleted.</Notice>
    );
  }
  // Direct developer link: the one-page sign-in with Developer already chosen.
  if (t === "code" || t === "name") {
    return (
      <OnePageSignIn
        session={r}
        sessionId={e}
        initialRole="dev"
        onEnter={(role) => (role === "dev" ? window.location.reload() : navigateTo(portalUrl("tester", e)))}
      />
    );
  } else {
    return <DevPortal session={r} myName={s} onLogout={_} />;
  }
}
function DevPortal({ session: e, myName: t, onLogout: a }) {
  let discussionUnread = useDiscussionUnread(e?.id, t, "dev");
  let profileEmojis = useProfileEmojis(e?.id);
  let [r, o] = useState([]);
  // All testers' findings, grouped by tester; the bottom tabs pick whose results to show.
  let [allF, setAllF] = useState({});
  let [schemaOld, setSchemaOld] = useState(false);
  let tabKey = `uat-pro-dev-tab-${e.id}-${t}`;
  let [devTab, setDevTabState] = useState(() => {
    try {
      return localStorage.getItem(tabKey) || "";
    } catch {
      return "";
    }
  });
  let setDevTab = (n) => {
    setDevTabState(n);
    try {
      localStorage.setItem(tabKey, n);
    } catch {}
  };
  let s = allF[devTab] || {};
  let [i, u] = useState({});
  let [d, c] = useState(true);
  let [p, h] = useState("");
  let [b, _, S, I] = useBaseUrlState(e.id, e.base_url);
  let [x, g] = useState(null);
  let [v, k] = useState("");
  let [C, m] = useState(false);
  let [f, w] = useState("all");
  let [T, A] = useState((() => !(typeof window !== "undefined" && window.innerWidth < MOBILE_BREAKPOINT)));
  let [listGrouped, setListGrouped] = useListGrouped();
  let devStepNotes = useDevStepNotes(e.id);
  let isNarrow = useIsMobile(MOBILE_BREAKPOINT);
  let isPhone = useIsMobile(640);
  let chat = useChatLayout(isPhone);
  let barHidden = useHideOnScroll(isPhone);
  // Phone layout: sheets for whose results / More, and panels opened from the More sheet.
  let [phoneTesterOpen, setPhoneTesterOpen] = useState(false);
  let [phoneMoreOpen, setPhoneMoreOpen] = useState(false);
  let [phoneRequest, setPhoneRequest] = useState(null);
  let [optionsSignal, setOptionsSignal] = useState(0);
  // Other findings: the fixed last tab in the tester tabs row; shown in place of the test details.
  let other = useOtherFindings(e.id);
  let [otherOpen, setOtherOpen] = useState(false);
  let popups = useDiscussionPopups({ sessionId: e?.id, testCases: r, currentTestId: x, chatVisible: chat.visible && !otherOpen });
  let sessionModules = Array.from(new Set(r.map((x) => String(x.module || "").trim()).filter(Boolean)));
  // Desktop: path chip clicks also open the page in the preview panel (in place of the test list).
  let [previewUrl, setPreviewUrl] = useState(null);
  let previewOn = e.preview_enabled === true;
  useEffect(() => {
    if (isNarrow || !previewOn) {
      setPreviewUrl(null);
      return;
    }
    let h = (ev) => ev.detail?.url && setPreviewUrl(ev.detail.url);
    window.addEventListener("uat-preview", h);
    return () => window.removeEventListener("uat-preview", h);
  }, [isNarrow, previewOn]);
  let [attn, setAttn] = useState({ unread: 0, readme: false, files: false, hasReadme: false, hasFiles: false });
  usePortalTabTitle(e, "Dev");
  useOpenLinkedTest(r, testerTabNames(e.testers, allF), g, setDevTab, { sessionId: e.id, role: "dev", selectedId: x, tab: devTab });
  useSearchShortcut(() => A(true), () => m(true), () => {
    k("");
    m(false);
  });
  let [j, M] = useState(null);
  let [W, V] = useState(false);
  let F = `uat-pro-dev-focus-${e.id}-${t}`;
  useEffect(() => {
    try {
      let $ = localStorage.getItem(F);
      if ($) {
        let H = JSON.parse($);
        if (Array.isArray(H) && H.length > 0) {
          M(new Set(H));
        }
      }
    } catch {}
  }, [F]);
  useEffect(() => {
    try {
      if (j && j.size > 0) {
        localStorage.setItem(F, JSON.stringify([...j]));
      } else {
        localStorage.removeItem(F);
      }
    } catch {}
  }, [j, F]);
  useEffect(() => {
    let $ = false;
    (async () => {
      c(true);
      let [H, K, te, ok] = await Promise.all([
        supabase.from("test_cases").select("*").eq("session_id", e.id).order("position"),
        supabase.from("findings").select("*").eq("session_id", e.id),
        supabase.from("done_marks").select("*").eq("session_id", e.id),
        findingsSchemaReady(),
      ]);
      if ($) {
        return;
      }
      if (!ok) {
        setSchemaOld(true);
        c(false);
        return;
      }
      if (H.error || K.error || te.error) {
        h((H.error || K.error || te.error).message);
        c(false);
        return;
      }
      o((H.data || []).filter((de) => !de.removed_at));
      let grouped = groupFindingsByTester(K.data);
      setAllF(grouped);
      // Open on the tab this dev used last, else the first tester.
      let names = sortTabsByDone(testerTabNames(e.testers, grouped), grouped, (H.data || []).filter((de) => !de.removed_at));
      let tab = names.includes(devTab) ? devTab : names[0] || "";
      if (tab !== devTab) setDevTab(tab);
      let P = grouped[tab] || {};
      let X = {};
      (te.data || []).forEach((de) => {
        X[de.test_case_id] ||= [];
        X[de.test_case_id].push({
          developer_name: de.developer_name,
          done_at: de.done_at,
          status: de.status || "fixed",
          note: de.note || "",
          fix_stage: de.fix_stage || null,
        });
      });
      u(X);
      c(false);
      let ve = (H.data || []).find((de) => isFailureStatus(P[de.id]?.status));
      g((ve || (H.data || [])[0])?.id || null);
    })();
    return () => {
      $ = true;
    };
  }, [e.id]);
  let se = useRef(i);
  useEffect(() => {
    se.current = i;
  }, [i]);
  let E = useRef({});
  let [D, O] = useState(() => new Set());
  useEffect(() => {
    let $ = supabase
      .channel(`dev-findings-${e.id}`)
      .on(
        "postgres_changes",
        {
          event: "*",
          schema: "public",
          table: "findings",
          filter: `session_id=eq.${e.id}`,
        },
        (H) => {
          setAllF((prev) => applyFindingEvent(prev, H));
        },
      )
      .subscribe();
    return () => {
      supabase.removeChannel($);
    };
  }, [e.id]);
  useEffect(() => {
    let $ = supabase
      .channel(`dev-done-${e.id}`)
      .on(
        "postgres_changes",
        {
          event: "*",
          schema: "public",
          table: "done_marks",
          filter: `session_id=eq.${e.id}`,
        },
        (H) => {
          if (H.eventType === "INSERT" || H.eventType === "UPDATE") {
            let K = H.new;
            u((te) => {
              let P = (te[K.test_case_id] || []).filter((X) => X.developer_name !== K.developer_name);
              return {
                ...te,
                [K.test_case_id]: [
                  ...P,
                  {
                    developer_name: K.developer_name,
                    done_at: K.done_at,
                    status: K.status || "fixed",
                    note: K.note || "",
                    fix_stage: K.fix_stage || null,
                  },
                ],
              };
            });
          } else if (H.eventType === "DELETE") {
            let K = H.old;
            u((te) => {
              let P = te[K.test_case_id] || [];
              return {
                ...te,
                [K.test_case_id]: P.filter((X) => X.developer_name !== K.developer_name),
              };
            });
          }
        },
      )
      .subscribe();
    return () => {
      supabase.removeChannel($);
    };
  }, [e.id]);
  let B = async ($, H, stage) => {
    let K = (se.current[$] || []).find((ve) => ve.developer_name === t);
    // A new Fixed mark starts as "not merged"; the dev switches it to "retest ready" once it's on the test site.
    let fixStage = H === "fixed" ? stage || (K?.status === "fixed" ? K.fix_stage || "retest_ready" : "not_merged") : null;
    let te = K?.note || "";
    if (!H && !te) {
      if (!K) {
        return;
      }
      u((de) => ({
        ...de,
        [$]: (de[$] || []).filter((N) => N.developer_name !== t),
      }));
      let { error: ve } = await supabase
        .from("done_marks")
        .delete()
        .eq("test_case_id", $)
        .eq("developer_name", t);
      if (ve) {
        console.error("Clear status failed:", ve);
      }
      return;
    }
    let P = new Date().toISOString();
    u((ve) => {
      let de = (ve[$] || []).filter((N) => N.developer_name !== t);
      return {
        ...ve,
        [$]: [
          ...de,
          {
            developer_name: t,
            done_at: P,
            status: H,
            note: te,
            fix_stage: fixStage,
          },
        ],
      };
    });
    let { error: X } = await supabase.from("done_marks").upsert(
      {
        test_case_id: $,
        session_id: e.id,
        developer_name: t,
        done_at: P,
        status: H,
        note: te,
        fix_stage: fixStage,
      },
      {
        onConflict: "test_case_id,developer_name",
      },
    );
    if (X && isFixStageSetupError(X)) {
      alert(`Saving "Not merged / Retest ready" needs a one-time Supabase setup. In the SQL Editor run:\n\n${FIX_STAGE_SETUP_SQL}`);
    }
    if (X) {
      console.error("Set status failed:", X);
    }
  };
  let ne = ($, H) => {
    {
      let old = (i[$] || []).find((N) => N.developer_name === t)?.note || "";
      if (H && H !== old && H.includes("@")) {
        sendPings({ sessionId: e.id, testCaseId: $, from: t, fromRole: "developer", testerTab: null, field: "Developer note", oldText: old, newText: H, names: sessionPeople(e) });
      }
    }
    u((K) => {
      let te = K[$] || [];
      let P = te.find((N) => N.developer_name === t);
      let X = P?.status || null;
      let keepStage = P?.fix_stage || null;
      let ve = P?.done_at || new Date().toISOString();
      let de = te.filter((N) => N.developer_name !== t);
      if (!H && !X) {
        return {
          ...K,
          [$]: de,
        };
      } else {
        return {
          ...K,
          [$]: [
            ...de,
            {
              developer_name: t,
              done_at: ve,
              status: X,
              note: H,
              fix_stage: keepStage,
            },
          ],
        };
      }
    });
    O((K) => {
      if (K.has($)) {
        return K;
      }
      let te = new Set(K);
      te.add($);
      return te;
    });
    clearTimeout(E.current[$]);
    E.current[$] = setTimeout(async () => {
      let K = (se.current[$] || []).find((te) => te.developer_name === t);
      if (!K || (!K.note && !K.status)) {
        let { error: te } = await supabase
          .from("done_marks")
          .delete()
          .eq("test_case_id", $)
          .eq("developer_name", t);
        if (te) {
          console.error("Note delete failed:", te);
        }
      } else {
        let { error: te } = await supabase.from("done_marks").upsert(
          {
            test_case_id: $,
            session_id: e.id,
            developer_name: t,
            done_at: K.done_at,
            status: K.status,
            note: K.note,
            ...(K.fix_stage ? { fix_stage: K.fix_stage } : {}),
          },
          {
            onConflict: "test_case_id,developer_name",
          },
        );
        if (te) {
          console.error("Note save failed:", te);
        }
      }
      O((te) => {
        if (!te.has($)) {
          return te;
        }
        let P = new Set(te);
        P.delete($);
        return P;
      });
    }, 600);
  };
  let he = ($) => severityRank($);
  let [devSeverity, setDevSeverity] = useState("All");
  let [devResult, setDevResult] = useState("All");
  let [devPriority, setDevPriority] = useState("All");
  let ie = (() => {
    let $ = r.filter((H) => {
      if (j && !j.has(H.id)) {
        return false;
      }
      let te = s[H.id]?.status || "Not Tested";
      let ve = (i[H.id] || []).find((N) => N.developer_name === t)?.status || null;
      if (
        (f === "failed" && !isIssueStatus(te)) ||
        (devResult !== "All" && te !== devResult) ||
        (f === "mywip" && ve !== "in_progress") ||
        (f === "myfixed" && ve !== "fixed")
      ) {
        return false;
      }
      if (devSeverity !== "All" && (getSeverity(s[H.id]?.bug_severity)?.value || "") !== devSeverity) {
        return false;
      }
      if (devPriority !== "All" && (H.priority || "") !== devPriority) {
        return false;
      }
      if (!v) {
        return true;
      }
      let de = v.toLowerCase();
      return (
        (H.test_id || "").toLowerCase().includes(de) ||
        (H.title || "").toLowerCase().includes(de) ||
        (H.module || "").toLowerCase().includes(de) ||
        (H.feature || "").toLowerCase().includes(de)
      );
    });
    if (f !== "failed") {
      return $;
    } else {
      return [...$].sort((H, K) => {
        let te = he(s[H.id]?.bug_severity);
        let P = he(s[K.id]?.bug_severity);
        if (te !== P) {
          return te - P;
        } else {
          return (H.position ?? 0) - (K.position ?? 0);
        }
      });
    }
  })();
  let ue = r.find(($) => $.id === x);
  let pe = ue ? s[ue.id] : null;
  let me = ue ? i[ue.id] || [] : [];
  let Y = me.find(($) => $.developer_name === t)?.status || null;
  // Tab counts follow the Focus filter when one is active.
  let inFocus = j ? r.filter(($) => j.has($.id)) : r;
  let fe = inFocus.filter(($) =>
    (i[$.id] || []).some((H) => H.developer_name === t && H.status === "in_progress"),
  ).length;
  let Ce = inFocus.filter(($) =>
    (i[$.id] || []).some((H) => H.developer_name === t && H.status === "fixed"),
  ).length;
  let be = inFocus.filter(($) => isIssueStatus(s[$.id]?.status)).length;
  if (listGrouped && !sameModuleForAll(r)) ie = sortByModuleGroups(ie);
  useSidebarArrowNav(ie, x, g);
  useEffect(() => setOtherOpen(false), [x]);
  if (d) {
    return <Notice>Loading session…</Notice>;
  }
  if (schemaOld) {
    return <Notice variant="error">{SCHEMA_UPDATE_MESSAGE}</Notice>;
  }
  if (p) {
    return <Notice variant="error">Could not load session: {p}</Notice>;
  }
  let tabNames = sortTabsByDone(testerTabNames(e.testers, allF), allF, r);
  let tabStats = testerTabStats(tabNames, allF, r);
  let xe = async () => {
    try {
      let { error: $ } = await supabase
        .from("done_marks")
        .delete()
        .eq("session_id", e.id)
        .eq("developer_name", t);
      if ($) {
        throw $;
      }
      u((H) => {
        let K = {};
        for (let te of Object.keys(H)) {
          let P = (H[te] || []).filter((X) => X.developer_name !== t);
          if (P.length > 0) {
            K[te] = P;
          }
        }
        return K;
      });
    } catch ($) {
      console.error("Reset failed:", $);
      alert("Could not reset your inputs. Check your connection and try again.");
    }
  };
  return (
    <BaseUrlContext.Provider value={b}>
    <PeopleContext.Provider value={{ names: sessionPeople(e), me: t }}>
    <ProfileEmojiContext.Provider value={profileEmojis}>
    <TestLinkContext.Provider value={(tc) => testLinkUrl(e.id, linkIdOf(tc), devTab)}>
    <TestNavContext.Provider value={!T && !isPhone ? (() => { let ni = ie.findIndex((z) => z.id === x); return { onShowList: () => A(true), pos: ni >= 0 ? ni + 1 : "–", total: ie.length, onPrev: ni > 0 ? () => g(ie[ni - 1].id) : null, onNext: ni >= 0 && ni < ie.length - 1 ? () => g(ie[ni + 1].id) : ni < 0 && ie.length ? () => g(ie[0].id) : null }; })() : null}>
      <div className="app-vh flex flex-col bg-gray-950 overflow-hidden text-gray-100 sm:pr-11">
      <div className="flex-1 min-h-0 flex">
        {previewUrl && <PreviewPanel url={previewUrl} onClose={() => setPreviewUrl(null)} onNavigate={setPreviewUrl} />}
        <div className={previewUrl ? "hidden" : "contents"}>
        <DevSidebar
          unread={discussionUnread.unread}
          optionsSignal={optionsSignal}
          reportLinkUrl={e.report_key ? reportUrl(e.id, e.report_key) : null}
          listGrouped={listGrouped}
          setListGrouped={setListGrouped}
          open={T}
          onClose={() => A(false)}
          onSetFixStage={($, H) => B($, "fixed", H)}
          onMarkRetestReady={async ($) => {
            await Promise.all($.map((H) => B(H, "fixed", "retest_ready")));
          }}
          sessionName={e.name}
          myName={t}
          onLogout={a}
          onReset={xe}
          testCases={r}
          findings={s}
          doneMarks={i}
          myWipCount={fe}
          myFixedCount={Ce}
          failedCount={be}
          visibleCases={ie}
          selectedId={x}
          onSelect={(id) => {
            setOtherOpen(false);
            g(id);
          }}
          search={v}
          setSearch={k}
          searchOpen={C}
          setSearchOpen={m}
          filter={f}
          setFilter={w}
          severityFilter={devSeverity}
          setSeverityFilter={setDevSeverity}
          resultFilter={devResult}
          setResultFilter={setDevResult}
          priorityFilter={devPriority}
          setPriorityFilter={setDevPriority}
          focusedIds={j}
          onClearFocus={() => M(null)}
          onOpenFocusModal={() => V(true)}
          baseUrl={b}
          setBaseUrl={_}
          hasBaseUrlOverride={S}
          resetBaseUrl={I}
        />
        </div>
        <div className="flex-1 min-w-0 flex flex-col relative" >
          {isPhone && (() => {
            let idx = ie.findIndex((z) => z.id === x);
            let cur = idx >= 0 ? ie[idx] : null;
            return (
              <PhoneTopBar
                testId={cur ? cur.test_id : "—"}
                pos={idx >= 0 ? idx + 1 : "–"}
                total={ie.length}
                viewing={devTab ? `${"Result: " + devTab}` : ""}
                onList={() => A(true)}
                onJump={() => {
                  A(true);
                  m(true);
                }}
                onPrev={idx > 0 ? () => g(ie[idx - 1].id) : null}
                onNext={idx >= 0 && idx < ie.length - 1 ? () => g(ie[idx + 1].id) : idx < 0 && ie.length ? () => g(ie[0].id) : null}
                onPickTester={() => setPhoneTesterOpen(true)}
                onMore={() => setPhoneMoreOpen(true)}
                moreDot={attn.unread > 0 || attn.readme || attn.files || (ue ? (discussionUnread.unread[ue.id] || 0) > 0 : false)}
              />
            );
          })()}
          {/* The "Show test list" button sits at the left end of the floating Pings / Read me row. */}
          {!T && !isPhone && (otherOpen || !ue) && (
            <button
              onClick={() => A(true)}
              className="fixed bottom-14 left-4 z-30 w-9 h-[34px] flex items-center justify-center bg-gray-900 border border-gray-700 rounded-sm shadow-lg text-gray-400 hover:text-gray-100 transition-transform duration-200 ease-out"
              style={{ transform: barHidden ? "translateY(46px)" : undefined }}
              title="Show test list"
            >
              <PanelLeftOpen className="w-4 h-4" />
            </button>
          )}
          {otherOpen ? (
            <OtherFindingsView other={other} sessionId={e.id} me={t} role="dev" modules={sessionModules} phone={isPhone} />
          ) : ue ? (
            <DevTestDetail
              phone={isPhone}
              testCase={ue}
              finding={pe}
              testerName={devTab}
              marks={me}
              myName={t}
              myStatus={Y}
              myFixStage={me.find(($) => $.developer_name === t)?.fix_stage || null}
              myNote={me.find(($) => $.developer_name === t)?.note || ""}
              noteIsSaving={D.has(ue.id)}
              onSetStatus={($) => B(ue.id, $)}
              onSetFixStage={($) => B(ue.id, "fixed", $)}
              onSetNote={($) => ne(ue.id, $)}
              devStepNotes={devStepNotes.forTester(ue.id, devTab)}
              onDevStepNote={devStepNotes.ok ? ($, H) => devStepNotes.save(ue.id, t, $, H, devTab) : null}
            />
          ) : (
            <div className="flex-1 flex items-center justify-center text-gray-500 text-sm">
              No test case selected.
            </div>
          )}
          <div className={`flex-shrink-0 transition-[margin] duration-200 ease-out ${isPhone ? "hidden" : ""}`} style={{ marginBottom: barHidden ? -46 : 0 }}>
            <TesterTabBar
              names={tabNames}
              active={devTab}
              onSelect={(n) => {
                setOtherOpen(false);
                setDevTab(n);
              }}
              extra={{ active: otherOpen, count: other.rows.length, onClick: () => setOtherOpen(true) }}
              stats={tabStats}
            />
          </div>
        </div>
        {ue && !otherOpen && (
          <ChatDock mode={chat.mode} open={chat.open} onClose={chat.close}>
            <DiscussionThread
              session={e}
              testCaseId={ue.id}
              myName={t}
              myRole="dev"
              aboutTester={devTab || null}
              onSeen={discussionUnread.seen}
              active={chat.visible}
              actions={chat.actions}
            />
          </ChatDock>
        )}
        <DiscussionPopup
          popup={popups.popup}
          phone={isPhone}
          spot={popupSpot({ mode: chat.mode, open: chat.open, phone: isPhone })}
          onDismiss={popups.dismiss}
          onOpen={() => {
            setOtherOpen(false);
            g(popups.popup.testCaseId);
            if (chat.mode === "panel") chat.setOpen(true);
            popups.dismiss();
          }}
        />
        <FocusModeModal
          open={W}
          onClose={() => V(false)}
          testCases={r.map(($) => ({
            __id: $.id,
            __rowNum: $.row_num,
            ID: $.test_id,
            Title: $.title,
            Module: $.module,
            Feature: $.feature,
          }))}
          currentFocusedIds={j}
          onApply={($) => M($)}
          sheetUrl={e.sheet_url || ""}
        />
        <TesterSampleFilesBar
          chat={{
            open: chat.open,
            unread: (ue ? (discussionUnread.unread[ue.id] || 0) > 0 : false),
            showButton: chat.mode === "panel" && !isPhone && !!ue && !otherOpen,
            onToggle: () => chat.setOpen(!chat.open),
            onClose: chat.close,
          }}
          sessionId={e.id}
          overviewUrl={e.report_key ? managerUrl(e.id, e.report_key) : null}
          lowered={barHidden}
          phone={isPhone}
          openRequest={phoneRequest}
          onRequestHandled={() => setPhoneRequest(null)}
          onAttention={setAttn}
          onOptions={() => setOptionsSignal((x) => x + 1)}
          sessionName={e.name}
          myName={t}
          role="developer"
          testCases={r}
          onOpenPing={(pg) => {
            if (pg.tester_tab && tabNames.includes(pg.tester_tab)) setDevTab(pg.tester_tab);
            g(pg.test_case_id);
          }}
        />
        {isPhone && (
          <Fragment>
            <PhoneTesterSheet
              open={phoneTesterOpen}
              onClose={() => setPhoneTesterOpen(false)}
              names={tabNames}
              active={devTab}
              me={null}
              stats={tabStats}
              onSelect={(n) => {
                setOtherOpen(false);
                setDevTab(n);
              }}
            />
            <PhoneMoreSheet
              onChat={ue && !otherOpen ? () => chat.setOpen(true) : null}
              chatUnread={(ue ? (discussionUnread.unread[ue.id] || 0) > 0 : false)}
              open={phoneMoreOpen}
              onClose={() => setPhoneMoreOpen(false)}
              attention={attn}
              hasReadme={attn.hasReadme}
              hasFiles={attn.hasFiles}
              overviewUrl={e.report_key ? managerUrl(e.id, e.report_key) : null}
              onOpen={setPhoneRequest}
              onOptions={() => setOptionsSignal((x) => x + 1)}
              onOther={() => setOtherOpen(true)}
              otherCount={other.rows.length}
            />
          </Fragment>
        )}
      </div>
      </div>
    </TestNavContext.Provider>
    </TestLinkContext.Provider>
    </ProfileEmojiContext.Provider>
    </PeopleContext.Provider>
    </BaseUrlContext.Provider>
  );
}
// ---------------------------------------------------------------------------
// Developer export: tests marked Fail / Blocked / Needs Review, as a PDF (via the
// browser's "Save as PDF") or a .docx that opens in Word and Google Docs.
// Screenshots are exported with their arrows, circles and text labels drawn in.
// ---------------------------------------------------------------------------
var EXPORT_ISSUE_STATUSES = [
  { value: "Fail", color: "#D93B3B" },
  { value: "Blocked", color: "#D98A10" },
  { value: "Needs Review", color: "#7C5CE0" },
  // Only used when "Export all" is ticked (colours for the report, not rows in the Include list).
  { value: "Pass", color: "#219D5F", extra: true },
  { value: "Not Tested", color: "#6b7280", extra: true },
];
var STEP_MARK = {
  done: { sym: "✓", label: "Done", color: "#16a34a" },
  review: { sym: "✓", label: "Works but needs review", color: "#ea580c" },
  blocked: { sym: "✗", label: "Unable to proceed", color: "#D93B3B" },
  unsure: { sym: "?", label: "Unsure", color: "#ea580c" },
};
var EXP_MARK = {
  done: { sym: "✓", label: "Met", color: "#16a34a" },
  blocked: { sym: "✗", label: "Not as expected", color: "#D93B3B" },
  unsure: { sym: "?", label: "Unsure", color: "#ea580c" },
};
var exportEsc = (e) =>
  String(e ?? "").replace(/[&<>"']/g, (t) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[t]);
var exportFileBase = (e) => `${String(e || "UAT").replace(/[\\/:*?"<>|]+/g, "-").trim()} - tests ${new Date().toISOString().slice(0, 10)}`;
// Draws a screenshot plus its annotations onto a canvas. Falls back to the plain URL if the image can't be read.
var renderAnnotatedShot = async (e) => {
  try {
    let t = await fetch(e.url);
    if (!t.ok) throw new Error("fetch");
    let a = await createImageBitmap(await t.blob());
    let r = Math.min(1, 1600 / a.width);
    let o = Math.round(a.width * r);
    let s = Math.round(a.height * r);
    let l = document.createElement("canvas");
    l.width = o;
    l.height = s;
    let i = l.getContext("2d");
    i.fillStyle = "#fff";
    i.fillRect(0, 0, o, s);
    i.drawImage(a, 0, 0, o, s);
    let u = Math.max(1, o / 900);
    i.strokeStyle = "#F05D5D";
    i.lineWidth = 3 * u;
    i.lineCap = "round";
    i.lineJoin = "round";
    (e.annotations || []).forEach((d) => {
      let c = d.x1 * o;
      let p = d.y1 * s;
      let h = d.x2 * o;
      let b = d.y2 * s;
      if (d.type === "arrow") {
        let _ = h - c;
        let S = b - p;
        let I = Math.hypot(_, S);
        if (I < 1) return;
        let x = Math.min(22 * u, Math.max(8 * u, I * 0.28));
        let g = Math.atan2(S, _);
        let v = Math.PI / 7;
        i.beginPath();
        i.moveTo(c, p);
        i.lineTo(h, b);
        i.moveTo(h - x * Math.cos(g - v), b - x * Math.sin(g - v));
        i.lineTo(h, b);
        i.lineTo(h - x * Math.cos(g + v), b - x * Math.sin(g + v));
        i.stroke();
      } else if (d.type === "circle") {
        i.beginPath();
        i.ellipse((c + h) / 2, (p + b) / 2, Math.max(1, Math.abs(h - c) / 2), Math.max(1, Math.abs(b - p) / 2), 0, 0, Math.PI * 2);
        i.stroke();
      } else if (d.type === "text" && d.text) {
        let _ = 18 * u;
        let S = 4 * u;
        let I = 8 * u;
        i.font = `600 ${_}px -apple-system, "Segoe UI", Roboto, Helvetica, Arial, sans-serif`;
        let x = Math.max(140 * u, o - c) - I * 2;
        let g = [];
        String(d.text)
          .split("\n")
          .forEach((C) => {
            let m = "";
            C.split(/(\s+)/).forEach((f) => {
              let w = m + f;
              if (i.measureText(w).width > x && m.trim()) {
                g.push(m.trimEnd());
                m = f.trimStart();
              } else {
                m = w;
              }
            });
            g.push(m);
          });
        let v = _ * 1.3;
        let k = Math.min(x, Math.max(...g.map((C) => i.measureText(C).width)));
        i.fillStyle = "#D93B3B";
        i.fillRect(c, p, k + I * 2, g.length * v + S * 2);
        i.fillStyle = "#fff";
        i.textBaseline = "top";
        g.forEach((C, m) => i.fillText(C, c + I, p + S + m * v + (v - _) / 2));
      }
    });
    let d = await new Promise((c) => l.toBlob(c, "image/jpeg", 0.88));
    return {
      dataUrl: l.toDataURL("image/jpeg", 0.88),
      bytes: new Uint8Array(await d.arrayBuffer()),
      width: o,
      height: s,
    };
  } catch {
    return { dataUrl: e.url, bytes: null, width: 0, height: 0 };
  }
};
// Collects everything needed for the report, in session order.
var collectIssueReport = (e, t, a, all = false) =>
  e
    .filter((r) => all || a.includes(t[r.id]?.status))
    .map((r) => {
      let o0 = t[r.id] || {};
      let o = { ...o0, status: o0.status || "Not Tested" };
      let s = o.step_checks || {};
      let l = o.step_notes || {};
      let i = parseExpectedChecklist(r.expected_result);
      return {
        tc: r,
        f: o,
        steps: (r.steps || []).map((u, d) => ({ text: u, mark: s[d], note: l[d] })),
        expectedIntro: i ? i.intro : null,
        expectedItems: i
          ? i.items.map((u, d) => ({ text: u, mark: s[`exp-${d}`], note: l[`exp-${d}`] }))
          : null,
      };
    });
// Export: other findings (not tied to a test), appended after the tests.
var otherStatusLabel = (st) => (OTHER_STATUS.find(([k]) => k === (st || "")) || OTHER_STATUS[0])[1];
var otherRetestLabel = (v) => (OTHER_RETEST.find(([k]) => k === (v || "")) || OTHER_RETEST[0])[1];
var otherFindingsHtml = (others) => {
  if (!others || !others.length) return "";
  let esc = (c) => exportFmt(c);
  let rows = others
    .map((o, n) => {
      let meta = [o.tester_name, o.created_at && new Date(o.created_at).toLocaleDateString(), o.module, o.location].filter(Boolean).map(exportEsc).join(" · ");
      let shots = (o.screenshots || [])
        .map((z, i) => `<figure><img src="${exportEsc(z.url)}" alt=""><figcaption>Fig. ${i + 1}</figcaption></figure>`)
        .join("");
      let links = (o.recordings || []).length ? `<ul class="links">${o.recordings.map((r) => `<li><a href="${exportEsc(r.url)}">${exportEsc(r.url)}</a></li>`).join("")}</ul>` : "";
      let dev = o.dev_reply || o.dev_status ? `<div class="note"><b>${exportEsc(o.dev_by || "Developer")}${o.dev_status ? ` · ${exportEsc(otherStatusLabel(o.dev_status))}` : ""}</b>${o.dev_reply ? `<br>${esc(o.dev_reply)}` : ""}</div>` : "";
      let rt = o.retest ? `<div class="sub">Re-tested: ${exportEsc(otherRetestLabel(o.retest))}</div>` : "";
      return `<div class="tc"><h3>#${n + 1} · ${exportEsc(o.type || "Finding")}</h3><div class="sub">${meta}</div><div class="box">${esc(o.details || "—")}</div>${shots}${links}${dev}${rt}</div>`;
    })
    .join("\n");
  return `<h2 class="pb">Other findings · ${others.length}</h2>\n${rows}`;
};
var otherFindingsDocx = (others) => {
  if (!others || !others.length) return [];
  let out = [new Paragraph({ pageBreakBefore: true, spacing: { after: 120 }, children: [new TextRun({ text: `Other findings · ${others.length}`, bold: true, size: 30 })] })];
  others.forEach((o, n) => {
    let meta = [o.tester_name, o.created_at && new Date(o.created_at).toLocaleDateString(), o.module, o.location].filter(Boolean).join(" · ");
    out.push(new Paragraph({ spacing: { before: 240, after: 40 }, children: [new TextRun({ text: `#${n + 1} · ${o.type || "Finding"}`, bold: true, size: 24 })] }));
    if (meta) out.push(new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: meta, size: 18, color: "666666" })] }));
    out.push(new Paragraph({ spacing: { after: 80 }, children: docxRuns(String(o.details || "—")) }));
    [...(o.screenshots || []).map((z, i) => [`Fig. ${i + 1}`, z.url]), ...(o.recordings || []).map((r, i) => [`Link ${i + 1}`, r.url])].forEach(([label, url]) =>
      out.push(new Paragraph({ children: [new ExternalHyperlink({ link: url, children: [new TextRun({ text: label, style: "Hyperlink", color: "0369A1", underline: {} })] })] })),
    );
    if (o.dev_reply || o.dev_status)
      out.push(
        new Paragraph({
          spacing: { before: 60 },
          children: [
            new TextRun({ text: `${o.dev_by || "Developer"}${o.dev_status ? ` · ${otherStatusLabel(o.dev_status)}` : ""}`, bold: true }),
            ...(o.dev_reply ? [new TextRun({ text: "", break: 1 }), ...docxRuns(String(o.dev_reply))] : []),
          ],
        }),
      );
    if (o.retest) out.push(new Paragraph({ children: [new TextRun({ text: `Re-tested: ${otherRetestLabel(o.retest)}`, size: 18, color: "666666" })] }));
  });
  return out;
};
var buildIssuesHtml = (e, t, a, others = [], discussion = {}) => {
  let r = (c) => exportFmt(c);
  let o = (c) => {
    let p = getTesterStatus(c);
    return `<span class="pill" style="border-color:${(EXPORT_ISSUE_STATUSES.find((h) => h.value === c) || {}).color || "#999"};color:${(EXPORT_ISSUE_STATUSES.find((h) => h.value === c) || {}).color || "#555"}">${exportEsc(p.label)}</span>`;
  };
  let s = (c, p) =>
    c
      ? `<span class="mark" style="background:${p[c]?.color || "#999"}">${p[c]?.sym || ""}</span>`
      : `<span class="mark empty"></span>`;
  let l = (c, p) =>
    `<li>${s(c.mark, p)}<div><div>${r(c.text)}${c.mark && p[c.mark] && c.mark !== "done" ? ` <span class="tag" style="color:${p[c.mark].color}">${exportEsc(p[c.mark].label)}</span>` : ""}</div>${c.note ? `<div class="note">${r(c.note)}</div>` : ""}</div></li>`;
  let i = e
    .map((c, p) => {
      let { tc: h, f: b } = c;
      let _ = getSeverity(b.bug_severity);
      let S = [h.module, h.feature].filter(Boolean).map(exportEsc).join(" › ");
      let I = (b.screenshots || [])
        .map(
          (g, v) =>
            `<figure><img src="${exportEsc(a[`${h.id}:${v}`]?.dataUrl || g.url)}" alt=""><figcaption><b>Fig. ${v + 1}</b> · ${exportEsc(g.name || "")}</figcaption></figure>`,
        )
        .join("");
      let x = (b.recordings || [])
        .map((g) => `<li><a href="${exportEsc(g.url)}">${exportEsc(g.url)}</a></li>`)
        .join("");
      return `<section class="test${p === 0 ? "" : " pb"}">
<div class="crumb">${exportEsc(h.test_id || "")}${S ? ` · ${S}` : ""}</div>
<h2>${exportEsc(h.title || "Untitled")}</h2>
<div class="meta">${o(b.status)}${_ ? `<span class="pill" style="border-color:#b45309;color:#b45309">${exportEsc(_.value)}</span>` : ""}${h.priority ? `<span class="pill">${exportEsc(h.priority)}</span>` : ""}${h.focus ? `<span class="pill">${exportEsc(h.focus)}</span>` : ""}<span class="who">${exportEsc(b.tested_by || "")}${b.updated_at ? ` · ${exportEsc(new Date(b.updated_at).toLocaleString())}` : ""}</span></div>
${h.pre_conditions ? `<h3>Pre-conditions</h3><p>${r(h.pre_conditions)}</p>` : ""}
${c.steps.length ? `<h3>Steps</h3><ol class="checks">${c.steps.map((g) => l(g, STEP_MARK)).join("")}</ol>` : ""}
${h.expected_result ? `<h3>Expected result</h3>${c.expectedItems ? `${c.expectedIntro ? `<p>${r(c.expectedIntro)}</p>` : ""}<ul class="checks">${c.expectedItems.map((g) => l(g, EXP_MARK)).join("")}</ul>` : `<p class="exp">${r(h.expected_result)}</p>`}` : ""}
${b.notes ? `<h3>Tester notes</h3><p class="box">${r(b.notes)}</p>` : ""}
${b.other_observations ? `<h3>Other observations</h3><p class="box">${r(b.other_observations)}</p>` : ""}
${(discussion[h.id] || []).length ? `<h3>Discussion</h3><div class="box">${discussion[h.id].map((g) => `<p>${r(g)}</p>`).join("")}</div>` : ""}
${x ? `<h3>Screen recordings</h3><ul class="links">${x}</ul>` : ""}
${I ? `<h3>Screenshots</h3>${I}` : ""}
</section>`;
    })
    .join("\n");
  let u = EXPORT_ISSUE_STATUSES.map((c) => ({ ...c, n: e.filter((p) => p.f.status === c.value).length })).filter((c) => c.n);
  let d = e
    .map(
      (c) =>
        `<tr><td class="mono">${exportEsc(c.tc.test_id || "")}</td><td>${exportEsc(c.tc.title || "")}</td><td>${o(c.f.status)}</td><td>${exportEsc(getSeverity(c.f.bug_severity)?.value || "")}</td></tr>`,
    )
    .join("");
  return `<!doctype html><html><head><meta charset="utf-8"><title>${exportEsc(exportFileBase(t))}</title>
<style>
@page{size:A4;margin:16mm 14mm}
*{box-sizing:border-box}
body{font:12px/1.5 -apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;color:#111;margin:0;padding:24px;max-width:820px;margin:0 auto}
h1{font-size:20px;margin:0 0 4px}h2{font-size:16px;margin:2px 0 6px}h3{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#666;margin:14px 0 4px}
p{margin:0 0 4px}.sub{color:#666;margin-bottom:14px}
.crumb{font:11px ui-monospace,Menlo,monospace;color:#047857}
.meta{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:6px}
.pill{border:1px solid #bbb;border-radius:3px;padding:1px 6px;font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.04em}
.who{color:#666;font-size:11px;margin-left:4px}
table{width:100%;border-collapse:collapse;margin:8px 0 4px}td,th{border-bottom:1px solid #e5e5e5;padding:5px 6px;text-align:left;vertical-align:top}th{font-size:10px;text-transform:uppercase;color:#666}
.mono{font-family:ui-monospace,Menlo,monospace;color:#047857;white-space:nowrap}
.checks{list-style:none;padding:0;margin:0}.checks li{display:flex;gap:8px;padding:4px 0;border-bottom:1px solid #f0f0f0;break-inside:avoid}
.mark{flex:0 0 16px;height:16px;border-radius:3px;color:#fff;font-size:11px;font-weight:700;display:inline-flex;align-items:center;justify-content:center;margin-top:1px}
.mark.empty{border:1.5px solid #ccc}
.tag{font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.06em}
.note{margin-top:3px;padding:4px 8px;background:#fff7ed;border-left:3px solid #f59e0b;border-radius:2px}
.exp{padding:6px 10px;background:#fffbeb;border-left:3px solid #f59e0b}
.box{padding:6px 10px;background:#f7f7f7;border-radius:3px}
.links{padding-left:16px;margin:0}.links a{color:#0369a1;word-break:break-all}
figure{margin:8px 0 12px;break-inside:avoid}figure img{max-width:100%;max-height:230mm;border:1px solid #ddd;display:block}figcaption{font-size:10px;color:#555;margin-top:3px}
.pb{break-before:page}
@media print{body{padding:0}}
</style></head><body>
<h1>${exportEsc(t || "UAT")} · tests</h1>
<div class="sub">Exported ${exportEsc(new Date().toLocaleString())} · ${e.length} test${e.length === 1 ? "" : "s"}${u.length ? ` · ${u.map((c) => `${c.n} ${exportEsc(getTesterStatus(c.value).label.toLowerCase())}`).join(" · ")}` : ""}</div>
<table><thead><tr><th>ID</th><th>Test</th><th>Result</th><th>Severity</th></tr></thead><tbody>${d}</tbody></table>
${i}
${otherFindingsHtml(others)}
</body></html>`;
};
var buildIssuesDocx = async (e, t, a, others = [], discussion = {}) => {
  let r = (c, p = {}) => docxRuns(String(c ?? ""), p);
  let o = (c) => new Paragraph({ spacing: { before: 220, after: 60 }, children: [new TextRun({ text: c.toUpperCase(), bold: true, size: 16, color: "666666" })] });
  let s = (c, p) => {
    let h = c.mark ? p[c.mark] : null;
    let b = [
      new Paragraph({
        spacing: { after: 40 },
        children: [
          new TextRun({ text: h ? `${h.sym}  ` : "☐  ", bold: true, color: h ? h.color.slice(1) : "999999" }),
          ...r(c.text),
          ...(h && c.mark !== "done" ? [new TextRun({ text: `  ${h.label.toUpperCase()}`, bold: true, size: 16, color: h.color.slice(1) })] : []),
        ],
      }),
    ];
    if (c.note) {
      b.push(
        new Paragraph({
          indent: { left: 360 },
          spacing: { after: 60 },
          shading: { fill: "FFF7ED" },
          border: { left: { style: BorderStyle.SINGLE, size: 12, color: "F59E0B", space: 6 } },
          children: r(c.note, { size: 20 }),
        }),
      );
    }
    return b;
  };
  let l = [];
  l.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun({ text: `${t || "UAT"} · tests` })] }));
  l.push(
    new Paragraph({
      spacing: { after: 200 },
      children: [new TextRun({ text: `Exported ${new Date().toLocaleString()} · ${e.length} test${e.length === 1 ? "" : "s"}`, color: "666666" })],
    }),
  );
  e.forEach((c) =>
    l.push(
      new Paragraph({
        spacing: { after: 40 },
        children: [
          new TextRun({ text: `${c.tc.test_id || ""}  `, bold: true, color: "047857" }),
          new TextRun({ text: c.tc.title || "" }),
          new TextRun({ text: `  ·  ${getTesterStatus(c.f.status).label}${getSeverity(c.f.bug_severity) ? ` · ${getSeverity(c.f.bug_severity).value}` : ""}`, color: "666666" }),
        ],
      }),
    ),
  );
  e.forEach((c) => {
    let { tc: p, f: h } = c;
    let b = getSeverity(h.bug_severity);
    l.push(
      new Paragraph({
        pageBreakBefore: true,
        children: [new TextRun({ text: [p.test_id, p.module, p.feature].filter(Boolean).join(" › "), color: "047857", size: 18 })],
      }),
    );
    l.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: p.title || "Untitled" })] }));
    l.push(
      new Paragraph({
        spacing: { after: 80 },
        children: [
          new TextRun({ text: getTesterStatus(h.status).label.toUpperCase(), bold: true, color: ((EXPORT_ISSUE_STATUSES.find((_) => _.value === h.status) || {}).color || "#555555").slice(1) }),
          ...(b ? [new TextRun({ text: `   ${b.value.toUpperCase()}`, bold: true, color: "B45309" })] : []),
          ...(p.priority ? [new TextRun({ text: `   ${p.priority}`, bold: true })] : []),
          ...(p.focus ? [new TextRun({ text: `   ${p.focus}`, color: "666666" })] : []),
          new TextRun({ text: `   ${h.tested_by || ""}${h.updated_at ? ` · ${new Date(h.updated_at).toLocaleString()}` : ""}`, color: "666666", size: 18 }),
        ],
      }),
    );
    if (p.pre_conditions) {
      l.push(o("Pre-conditions"));
      l.push(new Paragraph({ children: r(p.pre_conditions) }));
    }
    if (c.steps.length) {
      l.push(o("Steps"));
      c.steps.forEach((_, S) => l.push(...s({ ..._, text: `${S + 1}. ${_.text}` }, STEP_MARK)));
    }
    if (p.expected_result) {
      l.push(o("Expected result"));
      if (c.expectedItems) {
        if (c.expectedIntro) l.push(new Paragraph({ children: r(c.expectedIntro) }));
        c.expectedItems.forEach((_) => l.push(...s(_, EXP_MARK)));
      } else {
        l.push(new Paragraph({ shading: { fill: "FFFBEB" }, children: r(p.expected_result) }));
      }
    }
    if (h.notes) {
      l.push(o("Tester notes"));
      l.push(new Paragraph({ shading: { fill: "F5F5F5" }, children: r(h.notes) }));
    }
    if (h.other_observations) {
      l.push(o("Other observations"));
      l.push(new Paragraph({ shading: { fill: "F5F5F5" }, children: r(h.other_observations) }));
    }
    if ((discussion[p.id] || []).length) {
      l.push(o("Discussion"));
      discussion[p.id].forEach((g) => l.push(new Paragraph({ spacing: { after: 60 }, children: r(g) })));
    }
    if ((h.recordings || []).length) {
      l.push(o("Screen recordings"));
      h.recordings.forEach((_) =>
        l.push(
          new Paragraph({
            children: [new ExternalHyperlink({ link: _.url, children: [new TextRun({ text: _.url, style: "Hyperlink" })] })],
          }),
        ),
      );
    }
    if ((h.screenshots || []).length) {
      l.push(o("Screenshots"));
      h.screenshots.forEach((_, S) => {
        let I = a[`${p.id}:${S}`];
        if (I && I.bytes) {
          let x = Math.min(600, I.width);
          let g = Math.round((I.height * x) / I.width);
          if (g > 820) {
            x = Math.round((x * 820) / g);
            g = 820;
          }
          l.push(new Paragraph({ children: [new ImageRun({ type: "jpg", data: I.bytes, transformation: { width: x, height: g } })] }));
        } else {
          l.push(
            new Paragraph({
              children: [new ExternalHyperlink({ link: _.url, children: [new TextRun({ text: `(image) ${_.url}`, style: "Hyperlink" })] })],
            }),
          );
        }
        l.push(
          new Paragraph({
            spacing: { after: 160 },
            children: [new TextRun({ text: `Fig. ${S + 1}`, bold: true, size: 18 }), new TextRun({ text: `  ${_.name || ""}`, size: 18, color: "666666" })],
          }),
        );
      });
    }
  });
  l.push(...otherFindingsDocx(others));
  let i = new Document({
    styles: { default: { document: { run: { font: "Arial", size: 21 } } } },
    sections: [{ properties: { page: { margin: { top: 900, bottom: 900, left: 1000, right: 1000 } } }, children: l }],
  });
  return Packer.toBlob(i);
};
function ExportIssuesModal({ sessionName: e, testCases: t, findings: a, visibleCases: r, doneMarks: marks = {}, myName: me = "", onClose: o, reportLink = null }) {
  let [s, l] = useState(["Fail", "Blocked", "Needs Review"]);
  let [exportAll, setExportAll] = useState(false);
  // Which tests to export: the current sidebar list (default), this developer's own Fixing/Fixed tests, or the whole session.
  let myMarked = t.filter((C) => (marks[C.id] || []).some((m) => m.developer_name === me && (m.status === "in_progress" || m.status === "fixed")));
  let [i, u] = useState("list");
  let [d, c] = useState("pdf");
  let [p, h] = useState(null);
  let [b, _] = useState("");
  useEffect(() => {
    let C = (m) => {
      if (m.key === "Escape" && !p) o();
    };
    window.addEventListener("keydown", C);
    return () => window.removeEventListener("keydown", C);
  }, [o, p]);
  let S = i === "mine" ? myMarked : i === "list" ? r : t;
  let I = (C) => S.filter((m) => a[m.id]?.status === C).length;
  let x = collectIssueReport(S, a, s, exportAll);
  // Other findings (not tied to a test): optional, appended after the tests.
  let sid = t[0]?.session_id;
  let [others, setOthers] = useState(null);
  let [withOthers, setWithOthers] = useState(true);
  // Discussion threads: off by default; loaded only when ticked (team-only rules apply).
  let [withDiscussion, setWithDiscussion] = useState(false);
  let [discussion, setDiscussion] = useState(null);
  let [discussionFailed, setDiscussionFailed] = useState(false);
  useEffect(() => {
    if (!withDiscussion || !sid || discussion) return;
    setDiscussionFailed(false);
    supabase
      .from("test_case_messages")
      .select("*")
      .eq("session_id", sid)
      .order("created_at", { ascending: true })
      .then(({ data, error }) => {
        if (error) {
          console.error("Discussion load failed:", error);
          setDiscussionFailed(true);
          return;
        }
        let byTest = {};
        (data || []).forEach((m) => (byTest[m.test_case_id] ||= []).push(m));
        setDiscussion(Object.fromEntries(Object.entries(byTest).map(([k, v]) => [k, discussionExportLines(v)]).filter(([, v]) => v.length)));
      });
  }, [withDiscussion, sid]);
  let discForExport = withDiscussion ? discussion || {} : {};
  // Don't export without the discussion the user asked for.
  let discussionPending = withDiscussion && !!sid && !discussion;
  useEffect(() => {
    if (!sid) return;
    supabase
      .from("other_findings")
      .select("*")
      .eq("session_id", sid)
      .order("created_at", { ascending: true })
      .then(({ data, error }) => setOthers(error ? [] : data || []));
  }, [sid]);
  let g = x.reduce((C, m) => C + (m.f.screenshots || []).length, 0);
  let v = async () => {
    if (!x.length || p || discussionPending) return;
    _("");
    let C = d === "pdf" ? window.open("", "_blank") : null;
    if (C) {
      C.document.write('<p style="font:14px sans-serif;padding:24px;color:#555">Preparing the export…</p>');
    }
    try {
      let m = {};
      let f = 0;
      h(`Preparing screenshots 0/${g}`);
      for (let T of x) {
        for (let [A, j] of (T.f.screenshots || []).entries()) {
          m[`${T.tc.id}:${A}`] = await renderAnnotatedShot(j);
          f++;
          h(`Preparing screenshots ${f}/${g}`);
        }
      }
      if (d === "pdf") {
        h("Opening print view…");
        let T = buildIssuesHtml(x, e, m, withOthers ? others || [] : [], discForExport);
        if (C) {
          C.document.open();
          C.document.write(T);
          C.document.close();
          setTimeout(() => {
            try {
              C.focus();
              C.print();
            } catch {}
          }, 600);
        } else {
          downloadBlob(new Blob([T], { type: "text/html;charset=utf-8" }), `${exportFileBase(e)}.html`);
          _("Pop-ups are blocked, so the report downloaded as an .html file. Open it and print to PDF.");
        }
      } else {
        h("Building the document…");
        let T = await buildIssuesDocx(x, e, m, withOthers ? others || [] : [], discForExport);
        downloadBlob(T, `${exportFileBase(e)}.docx`);
      }
      h(null);
      if (d !== "pdf" || C) o();
    } catch (m) {
      if (C) C.close();
      h(null);
      _(m.message || "Export failed");
    }
  };
  let k = (C) => l(s.includes(C) ? s.filter((m) => m !== C) : [...s, C]);
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 modal-overlay" onClick={() => !p && o()}>
      <div className="bg-gray-900 border border-gray-700 rounded-sm w-full max-w-md shadow-2xl max-h-[calc(100vh-32px)] flex flex-col" onClick={(C) => C.stopPropagation()}>
        <div className="flex-shrink-0 flex items-center justify-between px-5 py-3 border-b border-gray-800">
          <h2 className="text-base font-bold text-gray-100">Export tests</h2>
          <button onClick={o} disabled={!!p} className="text-gray-400 hover:text-gray-100 p-1" title="Close">
            <X className="w-5 h-5" />
          </button>
        </div>
        <div className="flex-1 min-h-0 overflow-y-auto px-5 py-4 space-y-4">
          <div>
            <div className="text-xs font-medium text-gray-400 mb-1.5">From</div>
            <div className="border border-gray-800 rounded-sm divide-y divide-gray-800">
              {[
                { key: "list", title: "Current sidebar list", sub: "Uses your tab, filters and search", count: r.length },
                { key: "mine", title: "My In progress and Fixed tests", sub: "Tests you’ve marked In progress, Fixed or Ready to retest", count: myMarked.length },
                { key: "all", title: "All tests in this session", sub: "Everyone's, whoever is fixing them", count: t.length },
              ].map((C) => (
                <label key={C.key} className="flex items-center gap-3 px-3 py-2 text-sm cursor-pointer hover:bg-gray-800/50">
                  <input type="radio" name="export-scope" checked={i === C.key} onChange={() => u(C.key)} className="accent-emerald-500 w-4 h-4" />
                  <span className="flex-1 min-w-0">
                    <span className="block text-gray-100">{C.title}</span>
                    <span className="block text-[11px] text-gray-500 leading-snug">{C.sub}</span>
                  </span>
                  <span className="text-xs text-gray-500">{C.count}</span>
                </label>
              ))}
            </div>
            {i === "mine" && myMarked.length === 0 && (
              <div className="text-xs text-gray-500 mt-1.5">You haven’t marked any tests as In progress, Fixed or Ready to retest yet.</div>
            )}
          </div>
          <div>
            <div className="text-xs font-medium text-gray-400 mb-1.5">Include</div>
            <div className="border border-gray-800 rounded-sm divide-y divide-gray-800">
              {EXPORT_ISSUE_STATUSES.filter((C) => !C.extra).map((C) => (
                <label
                  key={C.value}
                  className={`flex items-center gap-3 px-3 py-2 text-sm ${exportAll ? "opacity-50 cursor-not-allowed" : "cursor-pointer hover:bg-gray-800/50"}`}
                >
                  <input
                    type="checkbox"
                    checked={exportAll || s.includes(C.value)}
                    disabled={exportAll}
                    onChange={() => k(C.value)}
                    className="accent-emerald-500 w-4 h-4"
                  />
                  <span className="flex-1 text-gray-100">{getTesterStatus(C.value).label}</span>
                  <span className="text-xs text-gray-500">{I(C.value)}</span>
                </label>
              ))}
              <label className="flex items-center gap-3 px-3 py-2 text-sm cursor-pointer hover:bg-gray-800/50">
                <input type="checkbox" checked={exportAll} onChange={() => setExportAll(!exportAll)} className="accent-emerald-500 w-4 h-4" />
                <span className="flex-1 min-w-0">
                  <span className="block text-gray-100">Export all</span>
                  <span className="block text-[11px] text-gray-500 leading-snug">Every test, including Pass and Not run</span>
                </span>
                <span className="text-xs text-gray-500">{S.length}</span>
              </label>
              {others && others.length > 0 && (
                <label className="flex items-center gap-3 px-3 py-2 text-sm cursor-pointer hover:bg-gray-800/50">
                  <input type="checkbox" checked={withOthers} onChange={() => setWithOthers(!withOthers)} className="accent-emerald-500 w-4 h-4" />
                  <span className="flex-1 min-w-0">
                    <span className="block text-gray-100">Other findings</span>
                    <span className="block text-[11px] text-gray-500 leading-snug">Not tied to a test, added after the tests</span>
                  </span>
                  <span className="text-xs text-gray-500">{others.length}</span>
                </label>
              )}
              <label className="flex items-center gap-3 px-3 py-2 text-sm cursor-pointer hover:bg-gray-800/50">
                <input type="checkbox" checked={withDiscussion} onChange={() => setWithDiscussion(!withDiscussion)} className="accent-emerald-500 w-4 h-4" />
                <span className="flex-1 min-w-0">
                  <span className="block text-gray-100">Include discussion</span>
                  <span className="block text-[11px] text-gray-500 leading-snug">Each test’s conversation, after its notes</span>
                  {discussionPending && !discussionFailed && <span className="block text-[11px] text-gray-400 leading-snug">Loading discussion…</span>}
                  {discussionPending && discussionFailed && (
                    <span className="block text-[11px] text-amber-300 leading-snug">Couldn’t load the discussion. Untick and tick again to retry.</span>
                  )}
                </span>
              </label>
            </div>
          </div>
          <div>
            <div className="text-xs font-medium text-gray-400 mb-1.5">Format</div>
            <div className="grid grid-cols-2 gap-2">
              {[
                { key: "pdf", title: "PDF", sub: "Opens the print view, then choose Save as PDF" },
                { key: "docx", title: "Google Docs / Word", sub: "Downloads a .docx. In Drive: Open with › Google Docs" },
              ].map((C) => (
                <button
                  key={C.key}
                  type="button"
                  onClick={() => c(C.key)}
                  aria-pressed={d === C.key}
                  className={`text-left p-3 border rounded-sm transition-colors ${d === C.key ? "border-emerald-600 bg-emerald-950/30" : "border-gray-800 hover:border-gray-700"}`}
                >
                  <div className="text-sm font-semibold text-gray-100">{C.title}</div>
                  <div className="text-[11px] text-gray-500 mt-0.5 leading-snug">{C.sub}</div>
                </button>
              ))}
            </div>
          </div>
          <div className="text-xs text-gray-400">
            {x.length} test{x.length === 1 ? "" : "s"} · {g} screenshot{g === 1 ? "" : "s"} (arrows, circles and labels included) · recordings as links
          </div>
          {b && <div className="text-xs text-amber-300">{b}</div>}
        </div>
        <div className="flex-shrink-0 flex items-center justify-end gap-2 px-5 py-3 border-t border-gray-800">
          {p && <span className="mr-auto text-xs text-gray-400">{p}</span>}
          <button onClick={o} disabled={!!p} className="px-3 py-1.5 text-sm text-gray-400 hover:text-gray-200">
            Cancel
          </button>
          <button
            onClick={v}
            disabled={!x.length || !!p || discussionPending}
            className="inline-flex items-center gap-1.5 px-4 py-1.5 text-sm rounded-sm font-medium bg-emerald-600 text-gray-950 hover:bg-emerald-500 disabled:bg-gray-700 disabled:text-gray-500"
          >
            <FileUp className="w-4 h-4" /> {p ? "Exporting…" : "Export"}
          </button>
        </div>
      </div>
    </div>
  );
}
function DevSidebar({
  open: e,
  onClose: t,
  sessionName: a,
  myName: r,
  onLogout: o,
  onReset: s,
  testCases: l,
  findings: i,
  doneMarks: u,
  myWipCount: d,
  myFixedCount: c,
  failedCount: p,
  visibleCases: h,
  selectedId: b,
  onSelect: _,
  search: S,
  setSearch: I,
  searchOpen: x,
  setSearchOpen: g,
  filter: v,
  setFilter: k,
  severityFilter: sevF = "All",
  setSeverityFilter: setSevF = () => {},
  resultFilter: resF = "All",
  setResultFilter: setResF = () => {},
  priorityFilter: priF = "All",
  setPriorityFilter: setPriF = () => {},
  focusedIds: C,
  unread = {},
  onClearFocus: m,
  onOpenFocusModal: f,
  baseUrl: w,
  setBaseUrl: T,
  hasBaseUrlOverride: A,
  resetBaseUrl: j,
  onSetFixStage: setFixStage = () => {},
  onMarkRetestReady: markRetestReady = async () => {},
  reportLinkUrl = null,
  listGrouped = true,
  setListGrouped = () => {},
  optionsSignal = 0,
}) {
  let [M, W] = useState(false);
  let [batchOpen, setBatchOpen] = useState(false);
  let mobile = useIsMobile(MOBILE_BREAKPOINT);
  let [sideW, setSideW] = useSidebarWidth();
  // This developer's own fixes that aren't merged yet (for the "Mark retest ready" batch on the Fixed tab).
  let myNotMerged = l.filter((D) => isNotMerged((u[D.id] || []).find((O) => O.developer_name === r)));
  let [V, F] = useState(false);
  let [se, E] = useState(false);
  // Phone: the More sheet's Options tile opens this panel's Options dialog.
  useEffect(() => {
    if (optionsSignal) E((v) => !v);
  }, [optionsSignal]);
  useEffect(() => {
    window.dispatchEvent(new CustomEvent("uat-options-state", { detail: !!se }));
  }, [se]);
  let [exportOpen, setExportOpen] = useState(false);
  let sevOf = (D) => getSeverity(i[D.id]?.bug_severity)?.value || "";
  // Counts (tabs, filter menus) follow the Focus filter when one is active.
  let lc = C ? l.filter((D) => C.has(D.id)) : l;
  let sevCounts = {};
  lc.forEach((D) => {
    let O = sevOf(D);
    sevCounts[O] = (sevCounts[O] || 0) + 1;
  });
  let resCounts = {};
  lc.forEach((D) => {
    let O = i[D.id]?.status || "Not Tested";
    resCounts[O] = (resCounts[O] || 0) + 1;
  });
  // Quick filters under the progress bar (from the live app): click to show only that tester result.
  let resultShortcuts = [
    { value: "Fail", label: "failed", text: "text-red-400", dot: "bg-red-500" },
    { value: "Blocked", label: "blocked", text: "text-orange-300", dot: "bg-orange-500" },
    { value: "Needs Review", label: "needs review", text: "text-yellow-300", dot: "bg-yellow-500" },
  ]
    .map((D) => ({ ...D, count: lc.filter((O) => i[O.id]?.status === D.value).length }))
    .filter((D) => D.count > 0);
  let priOptions = sortPriorities(Array.from(new Set(l.map((D) => D.priority).filter(Boolean))));
  let priHasNone = priOptions.length > 0 && l.some((D) => !D.priority);
  let devTabs = [
    { key: "all", label: "All", count: lc.length, hint: "Show all tests" },
    { key: "failed", label: "Needs attention", count: p, alert: p > 0, hint: "Tests this tester marked Fail, Blocked or Needs review" },
    { key: "mywip", label: "In progress", count: d, hint: "Tests you’ve marked In progress" },
    { key: "myfixed", label: "Fixed", count: c, hint: "Tests you’ve marked Fixed" },
  ];
  if (!e && !mobile) {
    return null;
  }
  let renderRow = (D) => {
    let O = i[D.id];
    let B = O?.status || "Not Tested";
    let he = u[D.id] || [];
    let mine = he.find((be) => be.developer_name === r);
    let ue = mine?.status || null;
    let pe = he.filter((be) => be.developer_name !== r && (be.status === "fixed" || be.status === "in_progress"));
    let fe = D.id === b;
    let Ce = ue === "fixed" && B === "Pass";
    let sev = getSeverity(O?.bug_severity);
    return (
      <button
        data-tc-id={D.id}
        key={D.id}
        onClick={() => { _(D.id); if (mobile) t(); }}
        onMouseOver={truncatedTitleTip}
        className={`w-full flex items-center gap-2 px-2 py-1.5 min-h-[32px] rounded-sm text-left transition-colors ${fe ? "bg-gray-800" : "hover:bg-gray-800/50"} ${Ce ? "opacity-50" : ""}`}
      >
        <StatusDot status={B} />
        <span className="font-mono text-[11px] text-gray-500 flex-shrink-0">{D.test_id || "—"}</span>
        <span
          data-ttl={D.title || "Untitled"}
          className={`flex-1 min-w-0 truncate text-[13px] ${fe ? "text-gray-100 font-medium" : "text-gray-400"}`}
        >
          {D.title || "Untitled"}
        </span>
        {sev && (
          <span className="text-[10px] text-gray-500 flex-shrink-0" title={`Severity: ${sev.value}, ${sev.description}`}>
            {sev.value}
          </span>
        )}
        {ue === "fixed" &&
          (() => {
            let nm = isNotMerged(mine);
            let flip = (be) => {
              be.stopPropagation();
              be.preventDefault();
              setFixStage(D.id, nm ? "retest_ready" : "not_merged");
            };
            return (
              <span
                role="button"
                tabIndex={0}
                onClick={flip}
                onKeyDown={(be) => {
                  if (be.key === "Enter" || be.key === " ") flip(be);
                }}
                className={`flex-shrink-0 rounded-sm ${nm ? "text-gray-500 hover:text-gray-300" : "text-sky-400 hover:text-sky-300"}`}
                title={nm ? "Fixed, not merged · Click to mark retest ready" : "Fixed, retest ready · Click to set back to not merged"}
              >
                <CircleCheck className="w-4 h-4" />
              </span>
            );
          })()}
        {ue === "in_progress" && (
          <span className="flex-shrink-0 text-wip-400" title="You’re working on this">
            <Clock className="w-4 h-4" />
          </span>
        )}
        {unread[D.id] > 0 && (
          <span className="flex-shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded-sm bg-emerald-500/20 text-emerald-300" title="New messages in the discussion">
            {unread[D.id]} new
          </span>
        )}
        {/* One badge per other developer, coloured by their mark: orange = in progress,
            blue outline = fixed but not ready to retest yet, solid blue = fixed and ready to retest. */}
        {pe.map((be) => {
          let fx = be.status === "fixed";
          let nm = isNotMerged(be);
          let n = be.developer_name;
          return (
            <span
              key={n}
              className={`flex-shrink-0 text-[10px] font-medium px-1 py-0.5 rounded-sm ${fx ? (nm ? "border border-sky-500/60 text-sky-300" : "bg-sky-500/25 text-sky-200") : "bg-wip-600/20 text-wip-300"}`}
              title={fx ? (nm ? `Fixed by ${n}, not ready to retest yet` : `Fixed by ${n}, ready to retest`) : `${n} is working on this`}
            >
              {nameInitials(n)}
            </span>
          );
        })}
      </button>
    );
  };
  return (
    <Fragment>
    {mobile && (
      <div
        className={`fixed inset-0 z-30 bg-black/50 transition-opacity duration-300 ${e ? "opacity-100" : "opacity-0 pointer-events-none"}`}
        onClick={t}
        aria-hidden="true"
      />
    )}
    <aside
      className={`bg-gray-900 border-r border-gray-800 flex flex-col ${mobile ? `overflow-hidden fixed inset-y-0 left-0 z-40 w-[min(320px,88vw)] shadow-2xl transition-transform duration-300 ease-out ${e ? "translate-x-0" : "-translate-x-[calc(100%+48px)]"}` : "relative flex-shrink-0"}`}
      style={mobile ? undefined : { width: sideW }}
      aria-hidden={mobile && !e ? true : undefined}
    >
      {!mobile && <SidebarResizeHandle width={sideW} setWidth={setSideW} />}
      <div className="px-3 pt-3 pb-3 border-b border-gray-800 flex flex-col gap-2">
        <div className="flex items-center gap-1.5 min-w-0 min-h-[28px]">
          <h2 className="flex-1 min-w-0 truncate text-sm font-semibold text-gray-100">{a}</h2>
          <button
            onClick={t}
            className="-mr-1 w-7 h-7 flex items-center justify-center rounded-sm text-gray-400 hover:bg-gray-800 hover:text-gray-100 flex-shrink-0"
            title="Hide test list"
            aria-label="Hide the test list"
          >
            <PanelLeftClose className="w-4 h-4" />
          </button>
          <LiveReportButton url={reportLinkUrl} />
          <button
            onClick={() => setExportOpen(true)}
            className="w-7 h-7 flex items-center justify-center rounded-sm text-gray-400 hover:bg-gray-800 hover:text-gray-100 flex-shrink-0"
            title="Export tests"
          >
            <FileUp className="w-4 h-4" />
          </button>
        </div>
        <div>
          <div className="flex h-1.5 rounded-full overflow-hidden bg-gray-800">
            <div className="bg-sky-500 transition-all" style={{ width: `${l.length ? (c / l.length) * 100 : 0}%` }} />
          </div>
          <div className="text-xs text-gray-400 mt-1.5">
            {c} of {l.length} fixed by you
          </div>
          {resultShortcuts.length > 0 && (
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 mt-1.5 text-xs" role="group" aria-label="Quick filters">
              {resultShortcuts.map((D) => {
                let O = resF === D.value;
                return (
                  <button
                    key={D.value}
                    onClick={() => {
                      if (O) {
                        setResF("All");
                        return;
                      }
                      setResF(D.value);
                      if (v === "mywip" || v === "myfixed") k("all");
                    }}
                    aria-pressed={O}
                    title={O ? "Click again to show all results" : `Show only ${D.label} tests`}
                    className={`group inline-flex items-center gap-1 ${D.text} transition-colors ${O ? "font-semibold" : ""}`}
                  >
                    <span className={`w-1.5 h-1.5 rounded-full flex-shrink-0 ${D.dot}`} />
                    <span className={`underline-offset-2 ${O ? "underline decoration-2" : "group-hover:underline"}`}>
                      {D.count} {D.label}
                    </span>
                    {O && <X className="w-3 h-3" />}
                  </button>
                );
              })}
            </div>
          )}
        </div>
        <div className="grid grid-cols-2 gap-0.5 p-0.5 bg-gray-800 rounded-sm text-xs" role="group" aria-label="Filter">
          {devTabs.map((D) => {
            let B = v === D.key;
            return (
              <button
                key={D.key}
                onClick={() => k(B && D.key !== "all" ? "all" : D.key)}
                title={B && D.key !== "all" ? "Click again to show all tests" : D.hint}
                aria-pressed={B}
                className={`h-7 px-2 flex items-center justify-between rounded-sm transition-colors ${B ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}
              >
                <span className="truncate">{D.label}</span>
                <span className={`tabular-nums ${D.alert && !B ? "text-red-400" : ""}`}>{D.count}</span>
              </button>
            );
          })}
        </div>
        {x ? (
          <SidebarSearch value={S} onChange={I} onClose={() => g(false)} />
        ) : (
          <div className="flex gap-1.5">
            <SidebarIconButton active={!!S} onClick={() => g(true)} title={`Search test cases (${SEARCH_SHORTCUT_LABEL})`}>
              <Search className="w-4 h-4" />
            </SidebarIconButton>
            <SidebarIconButton
              active={!!C}
              onClick={f}
              title={C ? `Focus filter active (${C.size} tests)` : "Focus on a hand-picked set of tests"}
            >
              <Filter className="w-4 h-4" />
            </SidebarIconButton>
            <FilterSelect value={resF} onChange={setResF} active={resF !== "All"}>
              <option value="All">Result</option>
              {TESTER_STATUSES.map((D) => (
                <option value={D.value} key={D.value}>
                  {D.label} ({resCounts[D.value] || 0})
                </option>
              ))}
            </FilterSelect>
            <FilterSelect value={sevF} onChange={setSevF} active={sevF !== "All"}>
              <option value="All">Severity</option>
            {SEVERITIES.map((D) => (
              <option value={D.value} key={D.value}>
                {D.value} ({sevCounts[D.value] || 0})
              </option>
            ))}
              <option value="">Not set ({sevCounts[""] || 0})</option>
            </FilterSelect>
          </div>
        )}
        {priOptions.length > 0 && (
          <div className="flex gap-1.5">
            <FilterSelect value={priF} onChange={setPriF} active={priF !== "All"}>
              <option value="All">All priorities</option>
              {priOptions.map((D) => (
                <option value={D} key={D}>
                  {D} ({l.filter((O) => O.priority === D).length})
                </option>
              ))}
              {priHasNone && <option value="">No priority</option>}
            </FilterSelect>
          </div>
        )}
        {C && <FocusChip count={C.size} total={l.length} onClear={m} />}
      </div>
      {batchOpen && (
        <MarkRetestReadyModal
          tests={myNotMerged}
          onClose={() => setBatchOpen(false)}
          onConfirm={async (ids) => {
            await markRetestReady(ids);
            setBatchOpen(false);
          }}
        />
      )}
      <div className="flex-1 overflow-y-auto">
        {h.length === 0 ? (
          <EmptyState
            hasAnyTests={l.length > 0}
            suggestions={[
              C && {
                label: "Clear focus",
                onClick: m,
              },
              v !== "all" && {
                label: "Show all tests",
                onClick: () => k("all"),
              },
              resF !== "All" && {
                label: "Clear tester result filter",
                onClick: () => setResF("All"),
              },
              sevF !== "All" && {
                label: "Clear severity filter",
                onClick: () => setSevF("All"),
              },
              priF !== "All" && {
                label: "Clear priority filter",
                onClick: () => setPriF("All"),
              },
              S && {
                label: "Clear search",
                onClick: () => I(""),
              },
            ]}
          />
        ) : (
          <ModuleGroupedList
            items={h}
            allTests={l}
            statusOf={(D) => i[D.id]?.status}
            selectedId={b}
            renderRow={renderRow}
            grouped={listGrouped}
          />
        )}
        {h.length > 0 && (v !== "all" || resF !== "All" || sevF !== "All" || priF !== "All" || S || C) && (
          <ShowAllFooter
            shown={h.length}
            total={l.length}
            onShowAll={() => {
              k("all");
              setResF("All");
              setSevF("All");
              setPriF("All");
              I("");
              g(false);
              if (C) m();
            }}
          />
        )}
      </div>
      {/* Floats above the bottom bar on every tab while any of your fixes aren't merged yet. */}
      {myNotMerged.length > 0 && (
        <div className="flex-shrink-0">
          <div className="flex items-center gap-2 pl-3 pr-2 py-2 bg-sky-500/15 border-t border-sky-500/50 text-xs">
            <span className="flex-1 min-w-0 text-sky-100">
              Mark retest ready for {myNotMerged.length} fix{myNotMerged.length === 1 ? "" : "es"}
            </span>
            <button
              onClick={() => setBatchOpen(true)}
              className="flex-shrink-0 h-7 px-2.5 rounded-sm bg-sky-600 text-white font-medium hover:bg-sky-500 whitespace-nowrap"
              title="Tick the fixes that made it onto the test site so testers are asked to retest them"
            >
              Mark
            </button>
          </div>
        </div>
      )}
      <SidebarFooter name={r} role="Developer" onSettings={() => E(true)} grouped={listGrouped} onToggleGrouped={sameModuleForAll(l) ? null : setListGrouped} />
      {exportOpen && (
        <ExportIssuesModal
          sessionName={a}
          testCases={l}
          findings={i}
          visibleCases={h}
          doneMarks={u}
          myName={r}
          onClose={() => setExportOpen(false)}
        />
      )}
      <SettingsModal
        open={!!se}
        baseUrl={w}
        setBaseUrl={T}
        hasBaseUrlOverride={A}
        resetBaseUrl={j}
        myName={r}
        roleLabel="Reviewing"
        myRole="dev"
        onSwitchRequested={() => W(true)}
        onResetRequested={s ? () => F(true) : undefined}
        resetDescription="Delete every In Progress / Fixed mark you've made in this session, along with any notes you wrote. Other developers' work is not affected."
        onClose={() => E(false)}
      />
      {M && (
        <ConfirmDialog
          title="Switch user?"
          message="You'll be returned to the role picker and signed out. Your saved progress for this session isn't affected."
          confirmLabel="Switch"
          onConfirm={() => {
            W(false);
            o();
          }}
          onCancel={() => W(false)}
        />
      )}
      {V && (
        <ConfirmDialog
          title="Reset all your inputs?"
          message="Every In Progress / Fixed mark and note you've made in this session will be permanently deleted. This action cannot be undone."
          confirmLabel="Reset everything"
          danger={true}
          onConfirm={() => {
            F(false);
            s();
          }}
          onCancel={() => F(false)}
        />
      )}
    </aside>
    </Fragment>
  );
}
function MarkRetestReadyModal({ tests: e, onClose: t, onConfirm: a }) {
  let [sel, setSel] = useState(() => new Set(e.map((r) => r.id)));
  let [busy, setBusy] = useState(false);
  useEffect(() => {
    let r = (o) => o.key === "Escape" && !busy && t();
    window.addEventListener("keydown", r);
    return () => window.removeEventListener("keydown", r);
  }, [busy]);
  let toggle = (r) =>
    setSel((o) => {
      let n = new Set(o);
      n.has(r) ? n.delete(r) : n.add(r);
      return n;
    });
  return (
    <div className="fixed inset-0 z-50 bg-black/70 flex items-center justify-center p-4 modal-overlay" onClick={() => !busy && t()}>
      <div className="w-full max-w-md bg-gray-900 border border-gray-800 rounded-sm shadow-xl flex flex-col max-h-[calc(100vh-32px)]" onClick={(r) => r.stopPropagation()}>
        <div className="px-5 py-4 border-b border-gray-800 flex items-start gap-3">
          <div className="flex-1">
            <div className="text-base font-bold text-gray-100">Mark retest ready</div>
            <div className="text-xs text-gray-500 mt-0.5">Untick any fixes that didn't make it into this deploy. Testers will be asked to re-test the rest.</div>
          </div>
          <button onClick={t} className="text-gray-500 hover:text-gray-200" title="Close">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="flex-1 overflow-y-auto px-5 py-3">
          <div className="flex items-center justify-between text-[11px] text-gray-500 mb-1.5">
            <span>{sel.size} of {e.length} selected</span>
            <button
              onClick={() => setSel(sel.size === e.length ? new Set() : new Set(e.map((r) => r.id)))}
              className="text-gray-400 hover:text-gray-200"
            >
              {sel.size === e.length ? "Untick all" : "Tick all"}
            </button>
          </div>
          <div className="border border-gray-800 rounded-sm divide-y divide-gray-800">
            {e.map((r) => (
              <label key={r.id} className="flex items-center gap-3 px-3 py-2 cursor-pointer hover:bg-gray-800/50">
                <input type="checkbox" checked={sel.has(r.id)} onChange={() => toggle(r.id)} className="accent-emerald-500 w-4 h-4" />
                <span className="min-w-0">
                  <span className="block font-mono text-[11px] text-emerald-400">{r.test_id || "—"}</span>
                  <span className="block text-sm text-gray-200 leading-snug">{r.title || "Untitled"}</span>
                </span>
              </label>
            ))}
          </div>
        </div>
        <div className="px-5 py-3 border-t border-gray-800 flex items-center justify-end gap-2">
          <button onClick={t} disabled={busy} className="px-3 py-2 text-sm text-gray-400 hover:text-gray-200">
            Cancel
          </button>
          <button
            disabled={sel.size === 0 || busy}
            onClick={async () => {
              setBusy(true);
              await a(e.filter((r) => sel.has(r.id)).map((r) => r.id));
            }}
            className="px-4 py-2 text-sm font-medium bg-emerald-600 hover:bg-emerald-500 disabled:opacity-40 disabled:cursor-not-allowed text-gray-950 rounded-sm flex items-center gap-2"
          >
            <Check className="w-4 h-4" strokeWidth={3} />
            {busy ? "Saving…" : `Mark ${sel.size} retest ready`}
          </button>
        </div>
      </div>
    </div>
  );
}
// Priority / focus-area helpers (values come straight from the imported sheet, e.g. "P0", "Security").
var priorityRank = (e) => {
  let t = String(e || "").match(/\d+/);
  return t ? parseInt(t[0], 10) : 99;
};
var sortPriorities = (e) => [...e].sort((t, a) => priorityRank(t) - priorityRank(a) || t.localeCompare(a));
var priorityBadgeClass = (e) => {
  let t = priorityRank(e);
  if (t === 0) return "bg-red-950/60 text-red-300 border-red-800";
  if (t === 1) return "bg-amber-950/50 text-amber-300 border-amber-800";
  if (t === 2) return "bg-sky-950/50 text-sky-300 border-sky-800";
  return "bg-gray-800 text-gray-300 border-gray-700";
};
function FilterSelect({ value: e, onChange: t, children: a, active: r }) {
  return (
    <select
      value={e}
      onChange={(o) => t(o.target.value)}
      className={`flex-1 min-w-0 h-8 pl-2.5 text-base sm:text-xs bg-gray-950 border rounded-sm focus:outline-none focus:border-gray-500 appearance-none cursor-pointer transition-colors ${r ? "border-gray-500 text-gray-100" : "border-gray-800 text-gray-300 hover:border-gray-700"}`}
      style={{
        backgroundImage: `url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'><path d='M3 4.5l3 3 3-3' stroke='%23A0A7B2' stroke-width='1.5' fill='none' stroke-linecap='round' stroke-linejoin='round'/></svg>")`,
        backgroundRepeat: "no-repeat",
        backgroundPosition: "right 8px center",
        paddingRight: "26px",
      }}
    >
      {a}
    </select>
  );
}
function SaveIndicator({ saving: e }) {
  return (
    <span className="inline-flex items-center gap-1.5 text-xs text-gray-500 flex-shrink-0">
      <span className={`w-1.5 h-1.5 rounded-full ${e ? "bg-[#FACC15] animate-pulse" : "bg-green-500"}`} />
      {e ? "Saving…" : "Saved"}
    </span>
  );
}
function EmptyState({ hasAnyTests: e, suggestions: t }) {
  let a = (t || []).filter(Boolean);
  return (
    <div className="p-6 text-center text-xs text-gray-500 space-y-3">
      <div>{e ? "No tests match the current view." : "No test cases yet."}</div>
      {a.length > 0 && (
        <div className="flex flex-col items-center gap-1.5">
          {a.map((r, o) => (
            <button
              onClick={r.onClick}
              className="text-emerald-400 hover:text-emerald-300 underline-offset-2 hover:underline"
              key={o}
            >
              {r.label}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}
function ConfirmDialog({
  title: e,
  message: t,
  confirmLabel: a = "Confirm",
  cancelLabel: r = "Cancel",
  danger: o = false,
  onConfirm: s,
  onCancel: l,
}) {
  useEffect(() => {
    let i = (u) => {
      if (u.key === "Escape") {
        l();
      }
    };
    window.addEventListener("keydown", i);
    return () => window.removeEventListener("keydown", i);
  }, [l]);
  return (
    <div className="fixed inset-0 z-50 bg-black/70 flex items-center justify-center p-4 modal-overlay" onClick={l}>
      <div
        className="bg-gray-900 border border-gray-700 rounded-sm w-full max-w-sm shadow-2xl max-h-[calc(100vh-32px)] overflow-y-auto"
        onClick={(i) => i.stopPropagation()}
      >
        <div className="px-5 py-4">
          <h3 className="text-sm font-bold text-gray-100 mb-1">{e}</h3>
          {t && <p className="text-xs text-gray-400 leading-relaxed">{t}</p>}
        </div>
        <div className="flex items-center justify-end gap-2 px-5 py-3 border-t border-gray-800">
          <button onClick={l} className="px-3 py-1.5 text-xs text-gray-400 hover:text-gray-200">
            {r}
          </button>
          <button
            onClick={s}
            autoFocus={true}
            className={`px-3 py-1.5 text-xs rounded-sm font-medium ${o ? "bg-red-600 hover:bg-red-500 text-white" : "bg-emerald-600 hover:bg-emerald-500 text-gray-950"}`}
          >
            {a}
          </button>
        </div>
      </div>
    </div>
  );
}
// Appearance (Settings): dark (default), light, or follow the device. Saved on this device.
var THEME_KEY = "uat-pro-theme";
var readThemeMode = () => {
  try {
    return localStorage.getItem(THEME_KEY) || "dark";
  } catch {
    return "dark";
  }
};
function applyThemeMode(m) {
  let light = m === "light" || (m === "system" && window.matchMedia && matchMedia("(prefers-color-scheme: light)").matches);
  document.documentElement.setAttribute("data-theme", light ? "light" : "dark");
}
if (typeof window !== "undefined" && window.matchMedia) {
  matchMedia("(prefers-color-scheme: light)").addEventListener("change", () => {
    if (readThemeMode() === "system") applyThemeMode("system");
  });
}
function ThemeSetting({ onPick = () => {} }) {
  let [m, setM] = useState(readThemeMode);
  let pick = (v) => {
    setM(v);
    onPick(v);
    try {
      localStorage.setItem(THEME_KEY, v);
    } catch {}
    applyThemeMode(v);
  };
  let opts = [
    { v: "dark", label: "Dark", icon: Moon },
    { v: "light", label: "Light", icon: Sun },
    { v: "system", label: "Match device", icon: Monitor },
  ];
  return (
    <div>
      <div className="text-[11px] text-gray-400 font-semibold mb-2">Appearance</div>
      <div className="grid grid-cols-3 gap-0.5 p-0.5 bg-gray-800 rounded-sm text-xs" role="radiogroup" aria-label="Appearance">
        {opts.map((o) => {
          let on = m === o.v;
          let Icon = o.icon;
          return (
            <button
              key={o.v}
              role="radio"
              aria-checked={on}
              onClick={() => pick(o.v)}
              className={`h-8 flex items-center justify-center gap-1.5 rounded-sm transition-colors ${on ? "bg-gray-700 text-gray-100 font-medium" : "text-gray-400 hover:text-gray-200"}`}
            >
              <Icon className="w-4 h-4" />
              {o.label}
            </button>
          );
        })}
      </div>
      <div className="text-[11px] text-gray-500 mt-1.5">Saved on this device.</div>
    </div>
  );
}
// Options → "What this session can show": each thing the app can display for a test, and whether
// this session has it. Anything missing is because the imported sheet didn't provide that column.
// (The original sheet isn't kept, so this is worked out from the imported tests.)
var IMPORT_FIELDS = [
  { key: "test_id", camel: "testId", label: "Test ID", col: "ID", desc: "Shown on every test and in links" },
  { key: "title", camel: "title", label: "Test title", col: "Title", desc: "The name of each test" },
  { key: "module", camel: "module", label: "Module groups", col: "Module", desc: "Module in the breadcrumb, and grouping the list by module" },
  { key: "feature", camel: "feature", label: "Feature", col: "Feature", desc: "Feature in the breadcrumb" },
  { key: "pre_conditions", camel: "preConditions", label: "Pre-conditions", col: "Pre-conditions", desc: "What to set up before testing" },
  { key: "test_data", camel: "testData", label: "Test data", col: "Test data", desc: "Data or files to use" },
  { key: "steps", camel: "steps", label: "Step checklist", col: "Steps", desc: "Steps testers tick off and leave notes on" },
  { key: "expected_result", camel: "expectedResult", label: "Expected result checklist", col: "Expected result", desc: "What testers check results against" },
  { key: "downstream_check", camel: "downstreamCheck", label: "Downstream check", col: "Downstream check", desc: "Follow-on effects to verify" },
  { key: "edge_case", camel: "edgeCase", label: "Edge case", col: "Edge case", desc: "Unusual situations to try" },
  { key: "initial_tester", camel: "initialTester", label: "Suggested tests", col: "Tester", desc: "Each tester’s own list (Suggested / All switch)" },
  { key: "priority", camel: "priority", label: "Priority", col: "Priority", desc: "Priority labels and the priority filter" },
  { key: "focus", camel: "focus", label: "Focus areas", col: "Focus area", desc: "Focus area labels and filter" },
  { key: "dev_branch_name", camel: "devBranchName", label: "Dev branch", col: "Dev branch", desc: "Which branch a test belongs to" },
];
var importFilled = (t, key) => {
  let v = t[key];
  if (Array.isArray(v)) return v.some((x) => String(x || "").trim());
  let s2 = String(v ?? "").trim();
  return !!s2 && s2 !== "—";
};
// parsed = tests straight from the sheet in the admin's Create session wizard (camelCase fields).
function ImportedDataSection({ testCases, parsed = false, heading = "What this session can show", fixHint = "To add something that’s missing, add the column to the sheet and ask your admin to re-import it.", defaultOpen = false }) {
  let [open, setOpen] = useState(defaultOpen);
  let n = testCases.length;
  let rows = IMPORT_FIELDS.map((f) => ({ ...f, count: testCases.filter((t) => importFilled(t, parsed ? f.camel : f.key)).length }));
  let none = rows.filter((r2) => r2.count === 0);
  return (
    <div>
      {heading && <div className="text-[11px] text-gray-400 font-semibold mb-2">{heading}</div>}
      {/* The About panel shows the grouped lists straight away, so the summary line would just repeat them. */}
      {!defaultOpen && (
      <div className="text-sm text-gray-200">
          {rows.length - none.length} of {rows.length} shown
          {none.length > 0 && !defaultOpen && <span className="text-gray-400"> · {none.length} missing because the sheet didn’t include them</span>}
        </div>
      )}
      {/* With the list always shown (About panel), the "Missing: …" line and the toggle would just repeat it. */}
      {!defaultOpen && none.length > 0 && (
        <div className="text-xs text-gray-400 mt-0.5">Missing: {none.map((r2) => r2.label).join(", ")}</div>
      )}
      {!defaultOpen && (
        <button onClick={() => setOpen(!open)} className="mt-1.5 text-xs text-gray-400 hover:text-gray-100 inline-flex items-center gap-1" aria-expanded={open}>
          <ChevronRight className={`w-3.5 h-3.5 transition-transform ${open ? "rotate-90" : ""}`} />
          {open ? "Hide details" : "Show details"}
        </button>
      )}
      {open && (
        // Grouped: what's shown (with what it's for) and what's missing (just the names, explained once).
        <div className={`${defaultOpen ? "mt-3" : "mt-2"} space-y-4`}>
          {rows.some((r2) => r2.count > 0) && (
            <div>
              <div className="text-xs font-medium text-gray-400 mb-1.5">Shown · {rows.filter((r2) => r2.count > 0).length}</div>
              <div className="border border-gray-800 rounded-sm divide-y divide-gray-800">
                {rows
                  .filter((r2) => r2.count > 0)
                  .map((r2) => (
                    <div key={r2.key} className="flex items-center gap-2.5 px-3 py-2 text-sm">
                      <CircleCheck className="w-4 h-4 flex-shrink-0 text-green-400" />
                      <div className="flex-1 min-w-0">
                        <div className="text-gray-100">{r2.label}</div>
                        <div className="text-xs text-gray-500">{r2.desc}</div>
                      </div>
                      {r2.count < n && <span className="text-xs text-gray-500 whitespace-nowrap">{r2.count} of {n} tests</span>}
                    </div>
                  ))}
              </div>
            </div>
          )}
          {none.length > 0 && (
            <div>
              <div className="text-xs font-medium text-gray-400 mb-0.5">Missing · {none.length}</div>
              <div className="text-xs text-gray-500 mb-1.5">The sheet didn’t include these columns, so they don’t appear in this session.</div>
              <div className="border border-gray-800 rounded-sm divide-y divide-gray-800">
                {none.map((r2) => (
                  <div key={r2.key} className="flex items-center gap-2.5 px-3 py-2 text-sm">
                    <CircleX className="w-4 h-4 flex-shrink-0 text-gray-600" />
                    <div className="flex-1 min-w-0 text-gray-400">{r2.label}</div>
                    {r2.col.toLowerCase() !== r2.label.toLowerCase() && <span className="text-xs text-gray-600 whitespace-nowrap">“{r2.col}” column</span>}
                  </div>
                ))}
              </div>
            </div>
          )}
          <div className="text-[11px] text-gray-500">{fixHint}</div>
        </div>
      )}
    </div>
  );
}
// Admin header: its own Appearance switch (same setting as Options in the portals).
function AdminThemeButton() {
  let [open, setOpen] = useState(false);
  let [, bump] = useState(0);
  let ref = useRef(null);
  useEffect(() => {
    if (!open) return;
    let down = (ev) => ref.current && !ref.current.contains(ev.target) && setOpen(false);
    let key = (ev) => ev.key === "Escape" && setOpen(false);
    document.addEventListener("mousedown", down);
    window.addEventListener("keydown", key);
    return () => {
      document.removeEventListener("mousedown", down);
      window.removeEventListener("keydown", key);
    };
  }, [open]);
  let light = document.documentElement.getAttribute("data-theme") === "light";
  return (
    <div className="relative" ref={ref}>
      <button
        onClick={() => setOpen(!open)}
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-label="Appearance"
        title={open ? undefined : "Appearance: dark, light or match device"}
        className={`h-[38px] w-[38px] flex items-center justify-center border rounded-sm transition-colors ${open ? "bg-gray-800 border-gray-600 text-gray-100" : "border-gray-700 text-gray-300 hover:text-gray-100 hover:border-gray-600"}`}
      >
        {light ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
      </button>
      {open && (
        <div className="absolute right-0 top-full mt-2 z-40 w-96 max-w-[calc(100vw-32px)] p-4 bg-gray-900 border border-gray-700 rounded-sm shadow-2xl">
          <ThemeSetting onPick={() => bump((x) => x + 1)} />
        </div>
      )}
    </div>
  );
}
// Options › Notifications: the new-message pop-up, on unless switched off in this browser.
function PopupSetting() {
  let [on, setOn] = useState(discussionPopupsOn);
  let flip = () => {
    let next = !on;
    setOn(next);
    try {
      localStorage.setItem(POPUP_PREF_KEY, next ? "on" : "off");
    } catch {}
  };
  return (
    <div>
      <div className="text-[11px] text-gray-400 font-semibold mb-2">Notifications</div>
      <label className="flex items-start gap-3 text-sm cursor-pointer">
        <input type="checkbox" checked={on} onChange={flip} className="accent-emerald-500 w-4 h-4 mt-0.5" />
        <span className="flex-1 min-w-0">
          <span className="block text-gray-100">Pop-up for new messages</span>
          <span className="block text-[11px] text-gray-500 leading-snug">A short pop-up when someone writes on another test. Badges and pings stay on.</span>
        </span>
      </label>
    </div>
  );
}
function SettingsModal({
  baseUrl: e,
  setBaseUrl: t,
  hasBaseUrlOverride: a,
  resetBaseUrl: r,
  myName: o,
  roleLabel: s,
  myRole = null,
  onSwitchRequested: l,
  onResetRequested: i,
  resetDescription: u,
  onClose: d,
  open = true,
}) {
  useEffect(() => {
    if (!open) return;
    let c = (p) => {
      if (p.key === "Escape") {
        d();
      }
    };
    window.addEventListener("keydown", c);
    return () => window.removeEventListener("keydown", c);
  }, [d, open]);
  // A side panel like Pings / Read me / About (a bottom sheet on phones). Clicking outside it closes it,
  // except on the rail's Options button, which toggles it itself.
  let panelRef = useRef(null);
  useEffect(() => {
    if (!open) return;
    let down = (ev) => {
      let tgt = ev.target;
      if (panelRef.current?.contains(tgt)) return;
      if (tgt.closest && (tgt.closest('[aria-label="Options"]') || tgt.closest(".modal-overlay"))) return;
      d();
    };
    let t = setTimeout(() => document.addEventListener("pointerdown", down), 0);
    let other = () => d();
    window.addEventListener("uat-close-options", other);
    return () => {
      clearTimeout(t);
      document.removeEventListener("pointerdown", down);
      window.removeEventListener("uat-close-options", other);
    };
  }, [d, open]);
  // Rendered at the page's top level: on phones the test list is a slid-away drawer, and anything fixed
  // inside it would be positioned off-screen with it.
  return createPortal(
    <Fragment>
      <div
        className={`sm:hidden fixed inset-0 z-30 bg-black/40 transition-opacity duration-300 ${open ? "opacity-100" : "opacity-0 pointer-events-none"}`}
        onClick={d}
        aria-hidden="true"
      />
      <aside
        ref={panelRef}
        role="dialog"
        aria-label="Options panel"
        aria-hidden={!open}
        className={`fixed z-40 bottom-0 right-0 sm:top-0 sm:right-11 w-full sm:w-[28rem] max-sm:h-[88dvh] max-sm:rounded-t-[6px] max-sm:border-t flex flex-col bg-gray-900 sm:border-l border-gray-700 shadow-2xl transition-transform duration-300 ease-out ${open ? "translate-x-0 translate-y-0" : "max-sm:translate-y-[105%] sm:translate-x-[calc(100%+120px)] pointer-events-none"}`}
      >
        <div className="flex-shrink-0 flex items-center gap-2.5 px-5 py-4 border-b border-gray-800">
          <div className="flex-1 min-w-0">
            <h3 className="text-base font-semibold text-gray-100">Options</h3>
            <div className="text-xs text-gray-500">Your appearance, links and account for this session.</div>
          </div>
          <button onClick={d} className="p-0.5 text-gray-500 hover:text-gray-200" title="Close (Esc)" aria-label="Close options">
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="flex-1 px-5 py-4 space-y-5 overflow-y-auto">
          {o && myRole && <ProfileEmojiSetting myName={o} myRole={myRole} />}
          {o && myRole && <div className="border-t border-gray-800" />}
          <ThemeSetting />
          <div className="border-t border-gray-800" />
          <PopupSetting />
          <div className="border-t border-gray-800" />
          <div>
            <div className="flex items-center justify-between mb-1.5">
              <label className="text-[11px] text-gray-400 font-semibold">
                Path chip prefix
              </label>
              {a && r && (
                <button
                  onClick={r}
                  className="text-[11px] text-gray-500 hover:text-gray-300"
                  title="Discard your override and follow the session's default"
                >
                  Reset to session default
                </button>
              )}
            </div>
            <input
              type="text"
              value={e}
              onChange={(c) => t(c.target.value)}
              placeholder="https://localhost:3000"
              autoCapitalize="off"
              autoComplete="off"
              spellCheck="false"
              className={`w-full px-2.5 py-1.5 text-xs font-mono bg-gray-950 border rounded-sm text-gray-100 placeholder-gray-600 focus:outline-none focus:ring-1 focus:ring-emerald-600 ${e ? "border-emerald-800" : "border-gray-800"}`}
            />
            <div className="text-[11px] text-gray-500 mt-2 leading-relaxed">
              {e ? (
                <Fragment>
                  Path chips like <span className="font-mono text-gray-400">/escalations</span> become
                  clickable links to{" "}
                  <span className="text-emerald-400 font-mono break-all">
                    {e.replace(/\/+$/, "")}/escalations
                  </span>{" "}
                  (opens in a new tab).
                </Fragment>
              ) : (
                <Fragment>
                  Path chips like <span className="font-mono text-gray-400">/escalations</span> are
                  click-to-copy. Add a prefix to make them clickable links.
                </Fragment>
              )}
            </div>
          </div>
          <div className="border-t border-gray-800" />
          <div>
            <div className="text-[11px] text-gray-400 font-semibold mb-2">
              Session
            </div>
            <div className="text-xs text-gray-400 mb-3">
              {s} as <span className="text-gray-100 font-medium">{o}</span>
            </div>
            <button
              onClick={() => {
                d();
                l();
              }}
              className="px-3 py-1.5 text-xs font-medium bg-gray-800 hover:bg-gray-700 border border-gray-700 text-gray-200 rounded-sm inline-flex items-center gap-1.5"
            >
              <ArrowLeft className="w-3 h-3" /> Switch user
            </button>
          </div>
          {i && (
            <Fragment>
              <div className="border-t border-gray-800" />
              <div>
                <div className="text-[11px] text-red-400 font-semibold mb-2">
                  Danger zone
                </div>
                {u && <div className="text-[11px] text-gray-500 mb-3 leading-relaxed">{u}</div>}
                <button
                  onClick={() => {
                    d();
                    i();
                  }}
                  className="px-3 py-1.5 text-xs font-medium bg-red-950/40 hover:bg-red-900/40 border border-red-900 text-red-300 hover:text-red-200 rounded-sm inline-flex items-center gap-1.5"
                >
                  <Trash2 className="w-3 h-3" /> Reset all my inputs
                </button>
              </div>
            </Fragment>
          )}
        </div>
      </aside>
    </Fragment>,
    document.body,
  );
}
// Search bar that takes over the sidebar's search/filter row while open.
// The X button (or Escape) clears the search and brings the row back.
// ⌘K / Ctrl+K: open the sidebar (if collapsed) and jump to its search box.
var isMacLike = typeof navigator !== "undefined" && /Mac|iPhone|iPad/i.test(navigator.platform || navigator.userAgent || "");
var SEARCH_SHORTCUT_LABEL = isMacLike ? "⌘K" : "Ctrl+K";
// Pressing it again while the search box is open closes the search (same as its × button).
function useSearchShortcut(openSidebar, openSearch, closeSearch = () => {}) {
  useEffect(() => {
    let h = (e) => {
      if ((e.metaKey || e.ctrlKey) && !e.altKey && !e.shiftKey && String(e.key).toLowerCase() === "k") {
        e.preventDefault();
        let open = document.querySelector("[data-sidebar-search]");
        if (open) {
          closeSearch();
          return;
        }
        openSidebar();
        openSearch();
        let tries = 0;
        let focus = () => {
          let el = document.querySelector("[data-sidebar-search]");
          if (el) {
            el.focus();
            el.select();
          } else if (tries++ < 10) requestAnimationFrame(focus);
        };
        requestAnimationFrame(focus);
      }
    };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, []);
}
function SidebarSearch({ value: e, onChange: t, onClose: a, className: r = "" }) {
  let o = () => {
    t("");
    a();
  };
  return (
    <div className={`flex gap-1.5 ${r}`}>
      <div className="relative flex-1 min-w-0">
        <Search className="w-3.5 h-3.5 absolute left-2.5 top-1/2 -translate-y-1/2 text-gray-500 pointer-events-none" />
        <input
          autoFocus={true}
          data-sidebar-search=""
          type="text"
          placeholder="Search ID, title, module, feature…"
          value={e}
          onChange={(l) => t(l.target.value)}
          onKeyDown={(l) => {
            if (l.key === "Escape") {
              o();
            }
          }}
          className="w-full h-8 pl-8 pr-12 text-base sm:text-xs bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm focus:outline-none focus:ring-1 focus:ring-emerald-500"
        />
        <kbd className="hidden sm:block absolute right-2 top-1/2 -translate-y-1/2 px-1 text-[10px] font-sans text-gray-500 border border-gray-700 rounded-sm pointer-events-none">
          {SEARCH_SHORTCUT_LABEL}
        </kbd>
      </div>
      <button
        onClick={o}
        className="flex-shrink-0 flex items-center justify-center w-8 h-8 border border-gray-700 bg-gray-800 text-gray-400 rounded-sm transition-colors hover:text-gray-100 hover:bg-gray-700"
        title="Close search"
        aria-label="Close search"
      >
        <X className="w-3.5 h-3.5" />
      </button>
    </div>
  );
}
function ScreenshotDropzone({ disabled: e, isUploading: t, onFiles: a }) {
  let r = useRef(null);
  let [o, s] = useState(false);
  return (
    <div
      onClick={() => {
        if (!e) {
          r.current?.click();
        }
      }}
      onDragOver={(l) => {
        l.preventDefault();
        if (!e) {
          s(true);
        }
      }}
      onDragLeave={() => s(false)}
      onDrop={(l) => {
        l.preventDefault();
        s(false);
        if (!e && l.dataTransfer.files.length > 0) {
          a(l.dataTransfer.files);
        }
      }}
      className={`border-2 border-dashed rounded-sm p-4 text-center transition-colors ${e ? "border-gray-800 bg-gray-900/40 cursor-wait" : o ? "border-emerald-500 bg-emerald-950/30 cursor-copy" : "border-gray-700 bg-gray-900/30 hover:border-emerald-600 hover:bg-emerald-950/10 cursor-pointer"}`}
    >
      {t ? (
        <div className="flex items-center justify-center gap-2 text-amber-400 text-xs">
          <span className="w-1.5 h-1.5 rounded-full bg-amber-400 animate-pulse" />
          <span>Uploading…</span>
        </div>
      ) : (
        <Fragment>
          <div className="text-sm text-gray-300">Click, drag, or paste screenshots</div>
          <div className="text-[10px] text-gray-500 mt-0.5">
            Tip: paste with Ctrl/Cmd+V anywhere on this page · max 10 MB per file
          </div>
        </Fragment>
      )}
      <input
        ref={r}
        type="file"
        accept="image/*"
        multiple={true}
        className="hidden"
        onChange={(l) => {
          if (l.target.files.length > 0) {
            a(l.target.files);
          }
          l.target.value = "";
        }}
      />
    </div>
  );
}
function ScreenshotThumb({ shot: e, idx: t, onRemove: a, onOpen: r }) {
  let _Component19 = r
    ? (s) => <button onClick={() => r(t)} className="block w-full text-left" title="View full size" {...s} />
    : (s) => <a href={e.url} target="_blank" rel="noopener noreferrer" className="block" {...s} />;
  return (
    <div className="relative group border border-gray-800 rounded-sm overflow-hidden bg-gray-950">
      <_Component19>
        <img
          src={e.url}
          alt={e.name || `Screenshot ${t + 1}`}
          className="w-full h-28 object-cover"
          loading="lazy"
        />
      </_Component19>
      {a && (
        <button
          onClick={(s) => {
            s.preventDefault();
            s.stopPropagation();
            a();
          }}
          className="absolute top-1.5 right-1.5 z-10 opacity-0 group-hover:opacity-100 bg-red-600 hover:bg-red-500 text-white p-1 rounded-sm shadow transition-opacity"
          title="Remove screenshot"
        >
          <Trash2 className="w-3.5 h-3.5" />
        </button>
      )}
      {/* Labelled by figure number (matches "#1" / "[Fig. 1]" links in notes) rather than the file name. */}
      <div className="px-2.5 py-1.5 text-sm font-medium text-gray-200 bg-gray-900 border-t border-gray-800">Fig. {t + 1}</div>
    </div>
  );
}
function ScreenshotLightbox({
  screenshots: e,
  startIdx: t = 0,
  onClose: a,
  editable: r = false,
  onAnnotationsChange: o,
}) {
  let s = Math.min(Math.max(t, 0), Math.max(0, (e?.length || 1) - 1));
  let [l, i] = useState(s);
  let u = e && e[l];
  let d = u?.annotations || [];
  let c = l > 0;
  let p = e && l < e.length - 1;
  let [h, b] = useState("select");
  let [_, S] = useState(null);
  let [I, x] = useState(null);
  let [editingText, setEditingText] = useState(null);
  useEffect(() => {
    b("select");
    S(null);
    x(null);
    setEditingText(null);
  }, [l]);
  let g = useRef(null);
  let v = useRef(null);
  let [k, C] = useState({
    w: 0,
    h: 0,
  });
  useEffect(() => {
    if (!g.current) {
      return;
    }
    let M = () => {
      let V = g.current.getBoundingClientRect();
      C({
        w: V.width,
        h: V.height,
      });
    };
    M();
    let W;
    if (typeof ResizeObserver !== "undefined") {
      W = new ResizeObserver(M);
      W.observe(g.current);
    } else {
      window.addEventListener("resize", M);
    }
    return () => {
      if (W) {
        W.disconnect();
      } else {
        window.removeEventListener("resize", M);
      }
    };
  }, [u?.url]);
  let m = (M) => {
    if (o) {
      o(l, M);
    }
  };
  let f = (M) => Math.max(0, Math.min(1, M));
  let w = (M, W) => {
    if (!v.current) {
      return {
        x: 0,
        y: 0,
      };
    }
    let V = v.current.getBoundingClientRect();
    return {
      x: f((M - V.left) / V.width),
      y: f((W - V.top) / V.height),
    };
  };
  useEffect(() => {
    let M = (W) => {
      let V = W.target?.tagName;
      if (V !== "INPUT" && V !== "TEXTAREA" && !W.target?.isContentEditable) {
        if (W.key === "Escape") {
          if (I) {
            x(null);
            return;
          }
          if (h !== "select") {
            b("select");
            return;
          }
          if (_) {
            S(null);
            return;
          }
          a();
          return;
        }
        if (W.key === "ArrowLeft" && c) {
          i((F) => F - 1);
          return;
        }
        if (W.key === "ArrowRight" && p) {
          i((F) => F + 1);
          return;
        }
        if ((W.key === "Delete" || W.key === "Backspace") && r && _) {
          W.preventDefault();
          m(d.filter((F) => F.id !== _));
          S(null);
        }
      }
    };
    window.addEventListener("keydown", M);
    return () => window.removeEventListener("keydown", M);
  }, [c, p, a, h, _, I, d, r, l]);
  let T = (M) => {
    if (!r || M.button !== 0) {
      return;
    }
    let { x: W, y: V } = w(M.clientX, M.clientY);
    if (h === "text") {
      M.preventDefault();
      let F = "t_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      m([
        ...d,
        {
          id: F,
          type: "text",
          x1: W,
          y1: V,
          x2: W,
          y2: V,
          text: "",
        },
      ]);
      S(F);
      setEditingText(F);
      return;
    }
    if (h === "arrow" || h === "circle") {
      M.preventDefault();
      let F = "a_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
      m([
        ...d,
        {
          id: F,
          type: h,
          x1: W,
          y1: V,
          x2: W,
          y2: V,
        },
      ]);
      S(F);
      x({
        mode: "create",
        id: F,
      });
      try {
        M.currentTarget.setPointerCapture(M.pointerId);
      } catch {}
      return;
    }
    S(null);
  };
  let A = (M) => {
    if (!I) {
      return;
    }
    let { x: W, y: V } = w(M.clientX, M.clientY);
    if (I.mode === "create" || I.mode === "endpoint-end") {
      m(
        d.map((F) =>
          F.id === I.id
            ? {
                ...F,
                x2: W,
                y2: V,
              }
            : F,
        ),
      );
    } else if (I.mode === "endpoint-start") {
      m(
        d.map((F) =>
          F.id === I.id
            ? {
                ...F,
                x1: W,
                y1: V,
              }
            : F,
        ),
      );
    } else if (I.mode === "move") {
      let F = W - I.origX;
      let se = V - I.origY;
      m(
        d.map((E) =>
          E.id !== I.id
            ? E
            : {
                ...E,
                x1: f(I.origAnn.x1 + F),
                y1: f(I.origAnn.y1 + se),
                x2: f(I.origAnn.x2 + F),
                y2: f(I.origAnn.y2 + se),
              },
        ),
      );
    }
  };
  let j = (M) => {
    if (I) {
      try {
        M.currentTarget.releasePointerCapture(M.pointerId);
      } catch {}
      if (I.mode === "create") {
        let W = d.find((V) => V.id === I.id);
        let tooSmall =
          W &&
          (W.type === "circle"
            ? Math.abs(W.x2 - W.x1) < 0.015 && Math.abs(W.y2 - W.y1) < 0.015
            : Math.hypot(W.x2 - W.x1, W.y2 - W.y1) < 0.02);
        if (tooSmall) {
          m(d.filter((F) => F.id !== I.id));
          S(null);
        }
        // Stay in the drawing tool so several marks can be added in a row.
      }
      x(null);
    }
  };
  if (u) {
    return (
      <div className="fixed inset-0 z-50 bg-black/90 flex items-center justify-center p-0 sm:p-4 modal-overlay" onClick={a}>
        {/* Phones: full screen, with the drawing tools on their own row and icon-only previous / next. */}
        <div className="w-full max-sm:h-full max-w-5xl flex flex-col" onClick={(M) => M.stopPropagation()}>
          <div className="flex flex-wrap items-center gap-2 px-3 sm:px-4 py-2.5 bg-gray-950 border-gray-800 sm:border sm:border-b-0 sm:rounded-t-sm flex-shrink-0 max-sm:pt-[max(10px,env(safe-area-inset-top))]">
            <span className="text-[10px] font-semibold px-1.5 py-0.5 bg-emerald-600 text-gray-950 border border-emerald-700 rounded-sm flex-shrink-0">
              Fig. {l + 1}
            </span>
            <span className="max-sm:hidden text-xs text-gray-300 truncate min-w-0 flex-1" title={u.name}>
              {u.name || `screenshot-${l + 1}`}
            </span>
            {e.length > 1 && (
              <span className="text-xs sm:text-[10px] text-gray-500 flex-shrink-0 tabular-nums">
                {l + 1} of {e.length}
              </span>
            )}
            <span className="sm:hidden flex-1" />
            {r && (
              <div className="flex items-center gap-2 max-sm:order-last max-sm:w-full max-sm:grid max-sm:grid-cols-4 max-sm:gap-1.5">
                {[
                  { key: "arrow", label: "Add arrow", Icon: Pencil, hint: "Click + drag on the image to draw arrows" },
                  { key: "circle", label: "Add circle", Icon: CircleIcon, hint: "Click + drag on the image to circle an area" },
                  { key: "text", label: "Add text", Icon: Type, hint: "Click on the image to add a text label" },
                ].map((M) => {
                  let W = h === M.key;
                  return (
                    <button
                      key={M.key}
                      onClick={() => {
                        b(W ? "select" : M.key);
                        S(null);
                      }}
                      aria-pressed={W}
                      className={`px-2 py-1 max-sm:h-10 max-sm:justify-center max-sm:text-[13px] text-[11px] rounded-sm border inline-flex items-center gap-1 flex-shrink-0 ${W ? "bg-red-900/50 border-red-700 text-red-100" : "bg-gray-800 border-gray-700 text-gray-300 hover:bg-gray-700"}`}
                      title={W ? "Click to finish (or press Esc)" : M.hint}
                    >
                      {W ? <Check className="w-3 h-3 max-sm:w-4 max-sm:h-4" /> : <M.Icon className="w-3 h-3 max-sm:w-4 max-sm:h-4" />}
                      <span className="sm:hidden">{W ? "Done" : M.key === "arrow" ? "Arrow" : M.key === "circle" ? "Circle" : "Text"}</span>
                      <span className="max-sm:hidden">{W ? `Done ${M.key === "arrow" ? "arrows" : M.key === "circle" ? "circles" : "text"}` : M.label}</span>
                    </button>
                  );
                })}
                {/* With a mark selected: delete just that one (phones have no Delete key). Otherwise: clear all. */}
                {_ ? (
                  <button
                    onClick={() => {
                      m(d.filter((z) => z.id !== _));
                      S(null);
                    }}
                    className="px-2 py-1 max-sm:h-10 max-sm:justify-center max-sm:text-[13px] text-[11px] rounded-sm bg-gray-950 border border-gray-800 text-red-300 hover:bg-gray-700 inline-flex items-center gap-1 flex-shrink-0"
                    title="Delete the selected mark"
                  >
                    <Trash2 className="w-3 h-3 max-sm:w-4 max-sm:h-4" /> Delete
                  </button>
                ) : d.length > 0 ? (
                  <button
                    onClick={() => {
                      m([]);
                      S(null);
                    }}
                    className="px-2 py-1 max-sm:h-10 max-sm:justify-center max-sm:text-[13px] text-[11px] rounded-sm bg-gray-950 border border-gray-800 text-gray-300 hover:bg-gray-700 hover:text-red-300 inline-flex items-center gap-1 flex-shrink-0"
                    title="Remove all arrows, circles and text on this screenshot"
                  >
                    <Trash2 className="w-3 h-3 max-sm:w-4 max-sm:h-4" /> Clear
                  </button>
                ) : (
                  <span className="max-sm:block hidden" />
                )}
              </div>
            )}
            <a
              href={u.url}
              target="_blank"
              rel="noopener noreferrer"
              className="p-1.5 max-sm:p-2 text-gray-400 hover:text-gray-100 flex-shrink-0"
              title="Open in new tab"
            >
              <ExternalLink className="w-4 h-4 max-sm:w-5 max-sm:h-5" />
            </a>
            <button
              onClick={a}
              className="p-1.5 max-sm:p-2 text-gray-400 hover:text-gray-100 flex-shrink-0"
              title="Close (Esc)"
              aria-label="Close"
            >
              <X className="w-4 h-4 max-sm:w-5 max-sm:h-5" />
            </button>
          </div>
          <div
            className="relative bg-black sm:border border-gray-800 flex items-center justify-center max-sm:flex-1 max-sm:min-h-0 sm:min-h-[300px]"
          >
            <div ref={g} className="relative inline-block">
              <img
                src={u.url}
                alt={u.name || `Screenshot ${l + 1}`}
                className="max-h-[75vh] max-sm:max-h-[calc(100dvh-190px)] max-w-full object-contain block select-none"
                draggable={false}
                key={u.url}
              />
              {k.w > 0 && (
                <svg
                  ref={v}
                  width={k.w}
                  height={k.h}
                  viewBox={`0 0 ${k.w} ${k.h}`}
                  className="absolute inset-0"
                  style={{
                    cursor: h === "arrow" || h === "circle" ? "crosshair" : h === "text" ? "text" : "default",
                    pointerEvents: r || d.length > 0 ? "auto" : "none",
                    touchAction: "none",
                  }}
                  onPointerDown={T}
                  onPointerMove={A}
                  onPointerUp={j}
                  onPointerCancel={j}
                >
                  {d.map((M) => {
                    if (M.type !== "arrow" && M.type !== "circle") {
                      return null;
                    }
                    let isCircle = M.type === "circle";
                    let W = M.x1 * k.w;
                    let V = M.y1 * k.h;
                    let F = M.x2 * k.w;
                    let se = M.y2 * k.h;
                    let E = _ === M.id;
                    let D = E ? "#FF8F8F" : "#F05D5D";
                    return (
                      <g key={M.id}>
                        {isCircle ? (
                          <Fragment>
                            {E && r && (
                              <rect
                                x={Math.min(W, F)}
                                y={Math.min(V, se)}
                                width={Math.abs(F - W)}
                                height={Math.abs(se - V)}
                                fill="none"
                                stroke="#FF8F8F"
                                strokeWidth={1}
                                strokeDasharray="4 4"
                                pointerEvents="none"
                              />
                            )}
                            <ellipse
                              cx={(W + F) / 2}
                              cy={(V + se) / 2}
                              rx={Math.abs(F - W) / 2}
                              ry={Math.abs(se - V) / 2}
                              stroke={D}
                              strokeWidth={E ? 4 : 3}
                              fill="none"
                              pointerEvents="none"
                            />
                          </Fragment>
                        ) : (
                          <path
                            d={arrowGeometry(W, V, F, se)}
                            stroke={D}
                            strokeWidth={E ? 4 : 3}
                            fill="none"
                            strokeLinecap="round"
                            strokeLinejoin="round"
                            pointerEvents="none"
                          />
                        )}
                        {r && (
                          <HitShape
                            circle={isCircle}
                            x1={W}
                            y1={V}
                            x2={F}
                            y2={se}
                            stroke="rgba(0,0,0,0.001)"
                            strokeWidth={18}
                            strokeLinecap="round"
                            style={{
                              cursor: h === "select" ? "move" : "crosshair",
                            }}
                            onPointerDown={(O) => {
                              if (h !== "select") {
                                return;
                              }
                              O.stopPropagation();
                              O.preventDefault();
                              S(M.id);
                              let { x: B, y: ne } = w(O.clientX, O.clientY);
                              x({
                                mode: "move",
                                id: M.id,
                                origAnn: {
                                  ...M,
                                },
                                origX: B,
                                origY: ne,
                              });
                              try {
                                O.currentTarget.setPointerCapture(O.pointerId);
                              } catch {}
                            }}
                          />
                        )}
                        {E && r && (
                          <Fragment>
                            <circle
                              cx={W}
                              cy={V}
                              r={8}
                              fill="#fff"
                              stroke="#F05D5D"
                              strokeWidth={2}
                              style={{
                                cursor: "crosshair",
                              }}
                              onPointerDown={(O) => {
                                if (h === "select") {
                                  O.stopPropagation();
                                  O.preventDefault();
                                  x({
                                    mode: "endpoint-start",
                                    id: M.id,
                                  });
                                  try {
                                    O.currentTarget.setPointerCapture(O.pointerId);
                                  } catch {}
                                }
                              }}
                            />
                            <circle
                              cx={F}
                              cy={se}
                              r={8}
                              fill="#fff"
                              stroke="#F05D5D"
                              strokeWidth={2}
                              style={{
                                cursor: "crosshair",
                              }}
                              onPointerDown={(O) => {
                                if (h === "select") {
                                  O.stopPropagation();
                                  O.preventDefault();
                                  x({
                                    mode: "endpoint-end",
                                    id: M.id,
                                  });
                                  try {
                                    O.currentTarget.setPointerCapture(O.pointerId);
                                  } catch {}
                                }
                              }}
                            />
                          </Fragment>
                        )}
                      </g>
                    );
                  })}
                </svg>
              )}
              {k.w > 0 &&
                d
                  .filter((M) => M.type === "text")
                  .map((M) => {
                    let W = _ === M.id;
                    let V = editingText === M.id && r;
                    let F = {
                      position: "absolute",
                      left: `${M.x1 * k.w}px`,
                      top: `${M.y1 * k.h}px`,
                      maxWidth: `${Math.max(140, k.w - M.x1 * k.w)}px`,
                      fontSize: "18px",
                      lineHeight: 1.3,
                      fontWeight: 600,
                      color: "#fff",
                      background: "#D93B3B",
                      padding: "4px 8px",
                      borderRadius: "3px",
                      whiteSpace: "pre-wrap",
                      wordBreak: "break-word",
                      boxShadow: W && r ? "0 0 0 2px #0b0f17, 0 0 0 4px #FF8F8F" : "0 1px 3px rgba(0,0,0,0.4)",
                      pointerEvents: !r || h === "arrow" || h === "circle" ? "none" : "auto",
                      touchAction: "none",
                      cursor: h === "select" ? "move" : "text",
                    };
                    let se = (E) => {
                      let D = E.trim();
                      setEditingText(null);
                      m(D ? d.map((O) => (O.id === M.id ? { ...O, text: E } : O)) : d.filter((O) => O.id !== M.id));
                      if (!D) S(null);
                    };
                    if (V) {
                      return (
                        <AnnotationTextInput
                          key={M.id}
                          initial={M.text || ""}
                          style={{ ...F, cursor: "text", minWidth: "140px", border: "none", outline: "none", resize: "none" }}
                          onCommit={se}
                        />
                      );
                    }
                    return (
                      <div
                        key={M.id}
                        style={F}
                        title={r && h === "select" ? "Drag to move · double-click to edit · Delete to remove" : undefined}
                        onPointerDown={(E) => {
                          if (!r) return;
                          E.stopPropagation();
                          E.preventDefault();
                          S(M.id);
                          if (h === "text") {
                            setEditingText(M.id);
                            return;
                          }
                          let { x: D, y: O } = w(E.clientX, E.clientY);
                          x({ mode: "move", id: M.id, origAnn: { ...M }, origX: D, origY: O });
                          try {
                            E.currentTarget.setPointerCapture(E.pointerId);
                          } catch {}
                        }}
                        onPointerMove={A}
                        onPointerUp={j}
                        onPointerCancel={j}
                        onDoubleClick={(E) => {
                          if (!r) return;
                          E.stopPropagation();
                          setEditingText(M.id);
                        }}
                      >
                        {M.text}
                      </div>
                    );
                  })}
            </div>
          </div>
          {(e.length > 1 || r) && (
            <div className="flex items-center justify-between px-3 py-2.5 bg-gray-950 border-gray-800 sm:border sm:border-t-0 sm:rounded-b-sm flex-shrink-0 gap-3 max-sm:pb-[max(10px,env(safe-area-inset-bottom))]">
              {e.length > 1 ? (
                <button
                  onClick={() => i((M) => M - 1)}
                  disabled={!c}
                  className="flex-shrink-0 flex items-center gap-1 px-2.5 py-1 max-sm:w-10 max-sm:h-10 max-sm:justify-center max-sm:border max-sm:border-gray-800 max-sm:rounded-sm text-sm text-gray-300 hover:text-gray-100 disabled:text-gray-700 disabled:cursor-not-allowed"
                  title="Previous (←)"
                  aria-label="Previous"
                >
                  <ChevronLeft className="w-3.5 h-3.5 max-sm:w-5 max-sm:h-5" /> <span className="max-sm:hidden">Previous</span>
                </button>
              ) : (
                <span />
              )}
              {r && (
                <span className="sm:hidden text-xs text-gray-400 text-center min-w-0 leading-snug">
                  {h === "arrow"
                    ? "Drag to draw arrows, then tap Done."
                    : h === "circle"
                      ? "Drag to circle an area, then tap Done."
                      : h === "text"
                        ? "Tap where the label goes and type."
                        : _
                          ? "Drag to move or reshape, or tap Delete."
                          : "Tap Arrow, Circle or Text to mark up."}
                </span>
              )}
              {r && (
                <span className="max-sm:hidden text-sm text-gray-300 text-center min-w-0">
                  {h === "arrow"
                    ? "Drag on the image to draw arrows. Add as many as you like, then click Done or press Esc."
                    : h === "circle"
                      ? "Drag across an area to circle it. Add as many as you like, then click Done or press Esc."
                      : h === "text"
                        ? "Click where the label should go and type. Enter to finish, Shift+Enter for a new line."
                      : _
                        ? "Drag the handles to reshape, drag the outline to move, Delete to remove."
                        : d.length > 0
                          ? "Click a mark to select it. Double-click text to edit. Press Esc to close."
                          : 'Pick "Add arrow", "Add circle" or "Add text", then use it on the image.'}
                </span>
              )}
              {e.length > 1 ? (
                <button
                  onClick={() => i((M) => M + 1)}
                  disabled={!p}
                  className="flex-shrink-0 flex items-center gap-1 px-2.5 py-1 max-sm:w-10 max-sm:h-10 max-sm:justify-center max-sm:border max-sm:border-gray-800 max-sm:rounded-sm text-sm text-gray-300 hover:text-gray-100 disabled:text-gray-700 disabled:cursor-not-allowed"
                  title="Next (→)"
                  aria-label="Next"
                >
                  <span className="max-sm:hidden">Next</span> <ChevronRight className="w-3.5 h-3.5 max-sm:w-5 max-sm:h-5" />
                </button>
              ) : (
                <span />
              )}
            </div>
          )}
        </div>
      </div>
    );
  } else {
    return null;
  }
}
// Inline editor for a text label on a screenshot. Enter (or clicking away) saves; Shift+Enter adds a line.
function AnnotationTextInput({ initial: e, style: t, onCommit: a }) {
  let [r, o] = useState(e);
  let s = useRef(null);
  let l = useRef(false);
  let i = (u) => {
    if (l.current) return;
    l.current = true;
    a(u);
  };
  useLayoutEffect(() => {
    let u = s.current;
    if (!u) return;
    u.style.height = "auto";
    u.style.height = `${u.scrollHeight}px`;
  }, [r]);
  useEffect(() => {
    let u = s.current;
    if (u) {
      u.focus();
      u.setSelectionRange(u.value.length, u.value.length);
    }
  }, []);
  return (
    <textarea
      ref={s}
      rows={1}
      value={r}
      placeholder="Type…"
      onChange={(u) => o(u.target.value)}
      onPointerDown={(u) => u.stopPropagation()}
      onKeyDown={(u) => {
        u.stopPropagation();
        if ((u.key === "Enter" && !u.shiftKey) || u.key === "Escape") {
          u.preventDefault();
          i(r);
        }
      }}
      onBlur={() => i(r)}
      className="placeholder-red-200"
      style={{ ...t, display: "block", overflow: "hidden", fontFamily: "inherit" }}
    />
  );
}
// Invisible, wide outline used to grab an arrow (line) or circle (ellipse) in the lightbox.
function HitShape({ circle: e, x1: t, y1: a, x2: r, y2: o, ...s }) {
  if (e) {
    return (
      <ellipse
        cx={(t + r) / 2}
        cy={(a + o) / 2}
        rx={Math.abs(r - t) / 2}
        ry={Math.abs(o - a) / 2}
        fill="none"
        pointerEvents="stroke"
        {...s}
      />
    );
  }
  return <line x1={t} y1={a} x2={r} y2={o} {...s} />;
}
function arrowGeometry(e, t, a, r) {
  let o = a - e;
  let s = r - t;
  let l = Math.hypot(o, s);
  if (l < 1) {
    return `M ${e} ${t}`;
  }
  let i = Math.min(22, Math.max(8, l * 0.28));
  let u = Math.PI / 7;
  let d = Math.atan2(s, o);
  let c = a - i * Math.cos(d - u);
  let p = r - i * Math.sin(d - u);
  let h = a - i * Math.cos(d + u);
  let b = r - i * Math.sin(d + u);
  return `M ${e} ${t} L ${a} ${r} M ${c} ${p} L ${a} ${r} L ${h} ${b}`;
}
function RecordingPlayer({ recordings: e, startIdx: t = 0, onClose: a }) {
  let r = Math.min(Math.max(t, 0), Math.max(0, (e?.length || 1) - 1));
  let [o, s] = useState(r);
  let l = e && e[o];
  let i = l ? parseRecordingUrl(l.url) : null;
  let u = o > 0;
  let d = e && o < e.length - 1;
  useEffect(() => {
    let c = (p) => {
      if (p.key === "Escape") {
        a();
        return;
      }
      if (p.key === "ArrowLeft" && u) {
        s((h) => h - 1);
      }
      if (p.key === "ArrowRight" && d) {
        s((h) => h + 1);
      }
    };
    window.addEventListener("keydown", c);
    return () => window.removeEventListener("keydown", c);
  }, [u, d, a]);
  if (l) {
    return (
      <div className="fixed inset-0 z-50 bg-black/90 flex items-center justify-center p-4 modal-overlay" onClick={a}>
        <div
          className="w-full max-w-4xl bg-gray-950 border border-gray-800 rounded-sm flex flex-col shadow-2xl"
          onClick={(c) => c.stopPropagation()}
        >
          <div className="flex items-center gap-2 px-4 py-2.5 border-b border-gray-800 flex-shrink-0">
            <span className="text-[10px] font-semibold px-1.5 py-0.5 bg-gray-900 text-emerald-300 border border-gray-700 rounded-sm flex-shrink-0">
              {i?.label || "Link"}
            </span>
            <span className="text-xs text-gray-400 truncate min-w-0 flex-1" title={l.url}>
              {l.url}
            </span>
            {e.length > 1 && (
              <span className="text-[10px] text-gray-500 flex-shrink-0 tabular-nums">
                {o + 1} of {e.length}
              </span>
            )}
            <a
              href={l.url}
              target="_blank"
              rel="noopener noreferrer"
              className="p-1.5 text-gray-400 hover:text-gray-100 flex-shrink-0"
              title="Open in new tab"
            >
              <ExternalLink className="w-4 h-4" />
            </a>
            <button
              onClick={a}
              className="p-1.5 text-gray-400 hover:text-gray-100 flex-shrink-0"
              title="Close (Esc)"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
          <div className="relative aspect-video bg-black">
            {i?.embed ? (
              <iframe
                src={i.embed}
                title={`Recording ${o + 1}`}
                className="absolute inset-0 w-full h-full"
                frameBorder="0"
                allow="autoplay; fullscreen; picture-in-picture; clipboard-write"
                allowFullScreen={true}
                key={i.embed}
              />
            ) : i?.isVideoFile ? (
              <video
                src={l.url}
                controls={true}
                autoPlay={true}
                className="absolute inset-0 w-full h-full"
                key={l.url}
              />
            ) : (
              <div className="absolute inset-0 flex flex-col items-center justify-center gap-3 p-8 text-center">
                <div className="text-sm text-gray-300">This link can't be embedded in the app.</div>
                <div className="text-xs text-gray-500">
                  Loom, YouTube, Google Drive, Vimeo, and direct video files play here. Anything else opens
                  externally.
                </div>
                <a
                  href={l.url}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-emerald-600 text-gray-950 text-xs font-medium rounded-sm hover:bg-emerald-500 mt-1"
                >
                  <ExternalLink className="w-3.5 h-3.5" /> Open in new tab
                </a>
              </div>
            )}
          </div>
          {e.length > 1 && (
            <div className="flex items-center justify-between px-3 py-2 border-t border-gray-800 flex-shrink-0">
              <button
                onClick={() => s((c) => c - 1)}
                disabled={!u}
                className="flex-shrink-0 flex items-center gap-1 px-2.5 py-1 text-sm text-gray-300 hover:text-gray-100 disabled:text-gray-700 disabled:cursor-not-allowed"
                title="Previous (←)"
              >
                <ChevronLeft className="w-3.5 h-3.5" /> Previous
              </button>
              <button
                onClick={() => s((c) => c + 1)}
                disabled={!d}
                className="flex-shrink-0 flex items-center gap-1 px-2.5 py-1 text-sm text-gray-300 hover:text-gray-100 disabled:text-gray-700 disabled:cursor-not-allowed"
                title="Next (→)"
              >
                Next <ChevronRight className="w-3.5 h-3.5" />
              </button>
            </div>
          )}
        </div>
      </div>
    );
  } else {
    return null;
  }
}
function DevMarkCard({ mark: e, forTester: ft = false }) {
  let t = e.status === "fixed";
  let nm = isNotMerged(e);
  let a = e.status === "in_progress";
  let pill = t
    ? nm
      ? { label: ft ? "Fixed, not on the test site yet" : "Fixed · not merged", cls: "border border-gray-600 text-gray-300" }
      : { label: ft ? "Fixed · ready to retest" : "Fixed · retest ready", cls: "bg-sky-500/15 text-sky-300" }
    : a
      ? { label: "In progress", cls: "bg-gray-800 text-gray-300" }
      : null;
  return (
    <div className="px-3 py-2 bg-gray-900 border border-gray-800 rounded-sm">
      <div className="flex items-center gap-2">
        <span className="text-sm font-medium text-gray-100">{e.developer_name}</span>
        {pill && <span className={`text-[11px] font-medium px-1.5 py-0.5 rounded-sm whitespace-nowrap ${pill.cls}`}>{pill.label}</span>}
        <span className="ml-auto text-xs text-gray-500" title={new Date(e.done_at).toLocaleString()}>
          {timeAgo(e.done_at)}
        </span>
      </div>
      {e.note ? (
        <div className="mt-1 text-[13px] text-gray-300 whitespace-pre-wrap">
          {normalizePath(e.note)}
        </div>
      ) : (
        <div className="mt-1 text-xs text-gray-500">No note left</div>
      )}
    </div>
  );
}
function DevTestDetail({
  testCase: e,
  finding: t,
  testerName: tn = "",
  marks: a,
  myName: r,
  myStatus: o,
  myFixStage: myStage = null,
  onSetFixStage: setStage = () => {},
  myNote: s,
  noteIsSaving: l,
  onSetStatus: i,
  onSetNote: u,
  devStepNotes: dsn = [],
  onDevStepNote: onDsn = null,
  phone = false,
}) {
  let d = e;
  let c = t || {};
  let p = c.status || "Not Tested";
  let h = isFailureStatus(p);
  let b = getTesterStatus(p);
  let [_, S] = useState(s);
  useEffect(() => {
    S(s);
  }, [d.id]);
  let [I, x] = useState(null);
  useEffect(() => {
    x(null);
  }, [d.id]);
  let [g, v] = useState(null);
  useEffect(() => {
    v(null);
  }, [d.id]);
  let k = a.filter((C) => C.developer_name !== r).sort((C, m) => new Date(C.done_at) - new Date(m.done_at));
  let shots = c.screenshots || [];
  let recs = c.recordings || [];
  let evidenceCount = shots.length + recs.length;
  let mine = (a || []).find((C) => C.developer_name === r);
  let sev = getSeverity(c.bug_severity);
  let waitingRetest = o === "fixed" && myStage !== "not_merged" && mine && (!c.updated_at || new Date(mine.done_at) > new Date(c.updated_at));
  let passedAfter = o === "fixed" && mine && p === "Pass" && c.updated_at && new Date(c.updated_at) > new Date(mine.done_at);
  // Your mark: In progress → Fixed (not on the test site yet) → Ready to retest.
  let myMark = o === "in_progress" ? "in_progress" : o === "fixed" ? (myStage === "not_merged" ? "fixed" : "ready") : null;
  let markOptions = [
    { key: "in_progress", label: "In progress", k: "I", icon: Clock, hint: "Let testers and devs know you’re working on this", on: "bg-wip-600 border-wip-600 text-white" },
    { key: "fixed", label: "Fixed", k: "F", icon: CircleCheck, hint: "Fixed, but not on the test site yet", on: "bg-sky-500/10 border-sky-500 text-sky-300" },
    { key: "ready", label: "Ready to retest", k: "R", icon: RefreshCw, hint: "On the test site: testers are asked to retest", on: "bg-sky-600 border-sky-600 text-white" },
  ];
  let pickMark = (key) => {
    if (myMark === key) return i(null);
    if (key === "in_progress") return i("in_progress");
    setStage(key === "fixed" ? "not_merged" : "retest_ready");
  };
  // I / F / R pick a mark (not while typing or with a dialog open).
  useEffect(() => {
    let h2 = (ev) => {
      if (ev.metaKey || ev.ctrlKey || ev.altKey || ev.defaultPrevented) return;
      if (isTypingTarget(ev.target) || I || g !== null || anyModalOpen()) return;
      let k2 = String(ev.key || "").toLowerCase();
      let key = k2 === "i" ? "in_progress" : k2 === "f" ? "fixed" : k2 === "r" ? "ready" : null;
      if (!key) return;
      ev.preventDefault();
      pickMark(key);
    };
    window.addEventListener("keydown", h2);
    return () => window.removeEventListener("keydown", h2);
  });
  let headerMeta = (
            <Fragment>
              {c.updated_at && p !== "Not Tested" ? (
                <span title={new Date(c.updated_at).toLocaleString()}>
                  Last edit{c.updated_by ? ` by ${c.updated_by}` : ""} · {timeAgo(c.updated_at)}
                </span>
              ) : (
                <span>{tn ? `${tn} hasn’t tested this yet` : "Not tested yet"}</span>
              )}
              {/* Saving your Dev status and note. */}
              <SaveIndicator saving={!!l} />
            </Fragment>
  );
  let headerMenu = (
                <TestOptionsMenu
                  tc={d}
                  clearLabel="Clear my dev status and note"
                  clearTitle="Clear your dev status and note?"
                  clearMessage="Your In progress / Fixed / Ready to retest status and your note on this test will be removed. The tester’s results and other developers’ work aren’t affected."
                  onClear={
                    o || _
                      ? () => {
                          S("");
                          u("");
                          if (o) i(null);
                        }
                      : null
                  }
                />
  );
  return (
    <FigureContext.Provider value={{ shots: c.screenshots || [], open: (f) => v(f) }}>
      <div className="flex-1 min-h-0 flex flex-col">
        {!phone && (
          <DetailHeader
            tc={d}
            meta={headerMeta}
            right={
              <HeaderRight menu={headerMenu}>
              <StatusPill status={p} />
              </HeaderRight>
            }
          />
        )}
        <div className="flex-1 overflow-y-auto">
          <div className={`max-w-[1180px] ${phone ? "px-4 pt-4 pb-8" : "pl-4 sm:pl-6 pr-16 sm:pr-6 pt-6 pb-24"}`}>
            {phone && <PhoneTitle tc={d} meta={headerMeta} menu={headerMenu} />}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-7">
              <TestDefinitionColumn c={d} p={c} ro={true} stepsCheckLeft={true} devNotes={dsn} myDevName={r} onDevNote={onDsn} />
              <div className="flex flex-col gap-5 min-w-0">
                <div className="border border-gray-800 rounded-sm bg-gray-900">
                  <div className="flex items-center gap-2 flex-wrap px-3 py-2.5 border-b border-gray-800">
                    <span className="text-sm font-medium text-gray-100">Result from {tn || "tester"}</span>
                    <StatusPill status={p} />
                    {sev && (
                      <span
                        className="px-1.5 py-0.5 text-xs border border-gray-700 rounded-sm text-gray-300"
                        title={`Severity: ${sev.value}, ${sev.description}`}
                      >
                        {sev.value}
                      </span>
                    )}
                    {c.updated_at && p !== "Not Tested" && (
                      <span className="ml-auto text-xs text-gray-500" title={new Date(c.updated_at).toLocaleString()}>
                        Last edit {timeAgo(c.updated_at)}
                      </span>
                    )}
                  </div>
                  <div className="p-3 flex flex-col gap-4">
                    {p === "Not Tested" && !c.notes ? (
                      <div className="text-sm text-gray-500">{tn || "This tester"} hasn’t tested this yet.</div>
                    ) : (
                      <Fragment>
                        <div>
                          <SectionLabel>Tester notes</SectionLabel>
                          <div className={`text-sm whitespace-pre-wrap ${c.notes ? "text-gray-200" : "text-gray-500"}`}>
                            {c.notes ? normalizePath(c.notes) : "No notes"}
                          </div>
                        </div>
                        {c.other_observations && (
                          <div>
                            <SectionLabel>Other observations</SectionLabel>
                            <div className="text-sm text-gray-200 whitespace-pre-wrap">
                              {normalizePath(c.other_observations)}
                            </div>
                          </div>
                        )}
                        <div>
                          <SectionLabel>
                            Evidence {evidenceCount > 0 && <span className="text-gray-500">{evidenceCount}</span>}
                          </SectionLabel>
                          {evidenceCount === 0 && <div className="text-sm text-gray-500">No screenshots or recordings</div>}
                          {shots.length > 0 && (
                            <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
                              {shots.map((C, m) => (
                                <ScreenshotThumb shot={C} idx={m} onOpen={(f) => v(f)} key={C.path || C.url || m} />
                              ))}
                            </div>
                          )}
                          <RecordingList recordings={recs} onPlay={(w) => x({ recordings: recs, startIdx: w })} />
                        </div>
                      </Fragment>
                    )}
                  </div>
                </div>
                {waitingRetest && (
                  <Callout tone="retest" icon={Clock} title={`Waiting for ${tn || "the tester"} to retest`}>
                    <div className="text-xs opacity-80">Any tester setting Fail, Blocked or Needs review again will clear your Fixed mark.</div>
                  </Callout>
                )}
                {passedAfter && (
                  <Callout tone="ok" icon={CircleCheck} title={`${tn || "The tester"} passed it after your fix`}>
                    <div className="text-xs opacity-80">{timeAgo(c.updated_at)}</div>
                  </Callout>
                )}
                <div className={phone ? "hidden" : ""}>
                  <SectionLabel>Dev status</SectionLabel>
                  {/* One control for the whole journey of a fix. Clicking the selected option clears your mark. */}
                  <div className="inline-flex flex-wrap gap-0.5 p-0.5 bg-gray-950 border border-gray-700 rounded-sm" role="radiogroup" aria-label="Dev status">
                    {markOptions.map((m2) => {
                      let on = myMark === m2.key;
                      let Icon = m2.icon;
                      return (
                        <button
                          key={m2.key}
                          role="radio"
                          aria-checked={on}
                          onClick={() => pickMark(m2.key)}
                          title={on ? `Click to clear (${m2.k})` : `${m2.hint} (${m2.k})`}
                          className={`inline-flex items-center gap-1.5 h-8 px-3 text-[13px] rounded-sm border transition-colors ${on ? `${m2.on} font-medium` : "border-transparent text-gray-400 hover:bg-gray-800 hover:text-gray-100"}`}
                        >
                          <Icon className="w-4 h-4" />
                          {m2.label}
                        </button>
                      );
                    })}
                  </div>
                  <div className="mt-1.5 text-xs text-gray-500">
                    {myMark === "in_progress"
                      ? "You’re working on it. Testers can see who’s on it."
                      : myMark === "fixed"
                        ? "Fixed, but not on the test site yet. Testers aren’t asked to retest."
                        : myMark === "ready"
                          ? "On the test site. Testers are asked to retest."
                          : "Not marked yet."}
                  </div>
                </div>
                <div>
                  <SectionLabel hint="visible to testers and other devs · @ to ping someone">Note</SectionLabel>
                  <MentionTextarea
                    value={_}
                    onChange={(C) => {
                      let m = prettyArrows(C.target.value);
                      S(m);
                      u(m);
                    }}
                    rows={3}
                    allowFigures={false}
                    placeholder="Type @ to ping someone."
                    className="w-full px-3 py-2 bg-gray-950 border border-gray-800 text-gray-100 placeholder-gray-500 rounded-sm text-base sm:text-sm focus:outline-none focus:border-gray-600 resize-y"
                  />
                </div>
                {k.length > 0 && (
                  <div>
                    <SectionLabel>
                      Other developers <span className="text-gray-500">{k.length}</span>
                    </SectionLabel>
                    <div className="flex flex-col gap-1.5">
                      {k.map((C) => (
                        <DevMarkCard mark={C} key={C.developer_name} />
                      ))}
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        </div>
        {phone && (
          <PhoneActionBar
            options={markOptions.map((m2) => ({
              key: m2.key,
              label: m2.key === "ready" ? "Retest" : m2.label,
              icon: m2.icon,
              onCls: m2.on,
              on: myMark === m2.key,
              onClick: () => pickMark(m2.key),
            }))}
          />
        )}
        {I && <RecordingPlayer recordings={I.recordings} startIdx={I.startIdx} onClose={() => x(null)} />}
        {g !== null && (c.screenshots || []).length > 0 && (
          <ScreenshotLightbox screenshots={c.screenshots || []} startIdx={g} onClose={() => v(null)} />
        )}
      </div>
    </FigureContext.Provider>
  );
}
var root = ReactDOM.createRoot(document.getElementById("root"));
root.render(<App />);
