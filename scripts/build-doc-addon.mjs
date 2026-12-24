// Copies doc-addon/files into doc-addon/build, the folder clasp pushes for the templates doc's script.
import { cpSync, mkdirSync, rmSync } from 'node:fs';
rmSync('doc-addon/build', { recursive: true, force: true });
mkdirSync('doc-addon/build', { recursive: true });
cpSync('doc-addon/files', 'doc-addon/build', { recursive: true });
console.log('doc-addon/build ready');
