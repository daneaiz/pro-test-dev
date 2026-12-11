// Tailwind setup for the app. The styles are generated once at build time (npm run build),
// instead of in the browser on every visit. Colour families read the theme variables in shell.html,
// so the whole app can switch between dark and light:
//   gray = neutrals; green/red/orange/yellow = Pass/Fail/Blocked/Needs review; sky/blue = "fixed, ready to retest";
//   emerald/indigo = primary actions; amber/violet/purple/teal = neutral highlights; wip = in progress; chip = path chips; dev = developer messages.
const fam = (name) =>
  Object.fromEntries([50, 100, 200, 300, 400, 500, 600, 700, 800, 900, 950].map((k) => [k, `rgb(var(--${name}-${k}) / <alpha-value>)`]));
const map = {
  gray: "gray", slate: "gray", zinc: "gray", neutral: "gray",
  emerald: "pri", indigo: "pri",
  amber: "ink", violet: "ink", purple: "ink", teal: "ink",
  green: "pass", red: "fail", rose: "fail", orange: "blocked", yellow: "review",
  sky: "retest", blue: "retest", wip: "wip", chip: "chip", dev: "dev",
};
module.exports = {
  content: ["./test-case-collaborator.jsx", "./lucide-shim.jsx"],
  future: { hoverOnlyWhenSupported: true },
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Instrument Sans"', "ui-sans-serif", "system-ui", "-apple-system", '"Segoe UI"', "sans-serif"],
        mono: ['"JetBrains Mono"', "ui-monospace", "SFMono-Regular", "Menlo", "Consolas", "monospace"],
      },
      borderRadius: { sm: "6px", DEFAULT: "6px", md: "6px" },
      colors: Object.fromEntries(Object.entries(map).map(([k, v]) => [k, fam(v)])),
    },
  },
};
