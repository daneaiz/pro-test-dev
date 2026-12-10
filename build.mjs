// Builds index.html (the whole app in one file) from test-case-collaborator.jsx + shell.html.
// Run: npm run build
import { build } from 'esbuild';
import { execFileSync } from 'child_process';
import fs from 'fs';
const r = await build({
  entryPoints: ['test-case-collaborator.jsx'], bundle: true, minify: true, format: 'iife',
  jsx: 'automatic', write: false, legalComments: 'none',
  // Icons: every lucide-react import is drawn with Google's Material Symbols instead.
  alias: { 'lucide-react': './lucide-shim.jsx' },
  define: {
    'process.env.NODE_ENV': '"production"',
    // Optional: build against another Supabase project (e.g. a test copy). Empty = the live one.
    'process.env.APP_SUPABASE_URL': JSON.stringify(process.env.APP_SUPABASE_URL || ''),
    'process.env.APP_SUPABASE_KEY': JSON.stringify(process.env.APP_SUPABASE_KEY || ''),
  },
});
const js = r.outputFiles[0].text.replace(/<\/script/gi, '<\\/script');
// Styles: generated once here (only the classes the app uses), instead of in the browser on every visit.
const css = execFileSync('npx', ['tailwindcss', '-c', 'tailwind.config.cjs', '-i', 'tailwind.css', '--minify'], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] });
const shell = fs.readFileSync('shell.html', 'utf8');
fs.writeFileSync('index.html', shell.replace('/*__TAILWIND_CSS__*/', () => css.replace(/<\/style/gi, '<\\/style')).replace('/*__APP_BUNDLE__*/', () => js));
console.log(`Built index.html (styles ${Math.round(css.length / 1024)} KB)`);
