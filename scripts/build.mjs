// Builds dist/ for `clasp push`: compiles src/*.ts and copies appsscript.json + Code.js unchanged.
// clasp push replaces ALL files in the Apps Script project, so Code.js must be in dist/
// or syncFromLegacySheet() would be deleted from the project.
import { rmSync, mkdirSync, copyFileSync, existsSync, readdirSync, readFileSync } from 'node:fs';
import { execSync } from 'node:child_process';

if (!existsSync('Code.js')) {
  console.error('Build stopped: Code.js is missing. Put the legacy Code.js (with syncFromLegacySheet) in this folder first.');
  process.exit(1);
}

rmSync('dist', { recursive: true, force: true });
mkdirSync('dist');
execSync('npx tsc', { stdio: 'inherit' });
copyFileSync('appsscript.json', 'dist/appsscript.json');
copyFileSync('Code.js', 'dist/Code.js'); // byte-for-byte copy, never compiled or edited

// All .js files share one global scope in Apps Script. A name declared twice (e.g. a second
// onOpen() in Code.js) either throws at load time or silently replaces the other one.
const seen = new Map();
const clashes = [];
for (const file of readdirSync('dist').filter((f) => f.endsWith('.js'))) {
  const src = readFileSync(`dist/${file}`, 'utf8');
  for (const m of src.matchAll(/^(?:async\s+)?(?:function\*?|const|let|var|class)\s+([A-Za-z_$][\w$]*)/gm)) {
    const name = m[1];
    if (seen.has(name)) clashes.push(`${name} (${seen.get(name)} and ${file})`);
    else seen.set(name, file);
  }
}
if (!seen.has('syncFromLegacySheet')) clashes.push('syncFromLegacySheet is missing from Code.js');
if (clashes.length) {
  console.error('Build stopped: duplicate or missing globals:\n  ' + clashes.join('\n  '));
  process.exit(1);
}
console.log(`dist/ ready for clasp push (${seen.size} globals, one onOpen in ${seen.get('onOpen')}).`);
