import {rm} from 'node:fs/promises';

const root = new URL('../', import.meta.url);

await Promise.all(
  ['build', 'dist'].map(directory =>
    rm(new URL(directory, root), {recursive: true, force: true})
  )
);
