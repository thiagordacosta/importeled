import {readFileSync,writeFileSync} from 'node:fs';

// Use only the anonymous project snapshot that is already public.
const source=readFileSync(new URL('../LED/data/comp-projects.js',import.meta.url),'utf8');
const snapshot=JSON.parse(source.split('window.compProjects = ')[1].trim().replace(/;$/,''));
writeFileSync(new URL('projects.generated.mjs',import.meta.url),'export default '+JSON.stringify(snapshot)+';\n');
