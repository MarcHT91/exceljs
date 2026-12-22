import {copyFile, cp, mkdir, readdir, readFile, writeFile} from 'node:fs/promises';
import {createRequire} from 'node:module';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

const require = createRequire(import.meta.url);
const {transformFileAsync} = require('@babel/core');
const presetEnvModule = require('@babel/preset-env');
const presetEnv = presetEnvModule.default || presetEnvModule;
const {build: esbuild} = require('esbuild');
const {nodeModulesPolyfillPlugin} = require('esbuild-plugins-node-modules-polyfill');

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const buildDir = path.join(root, 'build');
const distDir = path.join(root, 'dist');

const resolve = (...segments) => path.join(root, ...segments);

async function javascriptFiles(directory) {
  const entries = await readdir(directory, {withFileTypes: true});
  const files = await Promise.all(
    entries.map(async entry => {
      const entryPath = path.join(directory, entry.name);
      if (entry.isDirectory()) {
        return javascriptFiles(entryPath);
      }
      return entry.isFile() && entry.name.endsWith('.js') ? [entryPath] : [];
    })
  );
  return files.flat();
}

async function transpileFile(source, destination) {
  const result = await transformFileAsync(source, {
    babelrc: false,
    compact: false,
    configFile: false,
    filename: source,
    presets: [[presetEnv, {modules: 'commonjs', targets: {ie: '11'}}]],
    sourceFileName: path.relative(root, source),
    sourceMaps: true,
  });

  await mkdir(path.dirname(destination), {recursive: true});
  const mapName = `${path.basename(destination)}.map`;
  await writeFile(destination, `${result.code}\n//# sourceMappingURL=${mapName}\n`);
  await writeFile(`${destination}.map`, JSON.stringify(result.map));
}

async function transpileDirectory(sourceDirectory, destinationDirectory) {
  const files = await javascriptFiles(sourceDirectory);
  for (const source of files) {
    const relative = path.relative(sourceDirectory, source);
    await transpileFile(source, path.join(destinationDirectory, relative));
  }
}

async function bundle(entry, output, minify = false) {
  const date = new Date()
    .toLocaleDateString('en-GB', {day: '2-digit', month: '2-digit', year: 'numeric'})
    .replaceAll('/', '-');

  await esbuild({
    banner: minify ? {js: `/*! exceljs-renewed (ExcelJS fork) ${date} */`} : undefined,
    bundle: true,
    entryPoints: [resolve(entry)],
    format: 'iife',
    globalName: 'ExcelJS',
    logLevel: 'warning',
    minify,
    outfile: resolve(output),
    platform: 'browser',
    plugins: [
      nodeModulesPolyfillPlugin({
        fallback: 'empty',
        globals: {Buffer: true, process: true},
      }),
    ],
    sourcemap: 'linked',
    target: ['es2020'],
  });
}

async function stripUseStrict(output) {
  const file = resolve(output);
  const source = await readFile(file, 'utf8');
  const stripped = source.replace(
    /^([ \t]*)(?:"use strict"|'use strict')(;?[ \t]*\r?)$/gm,
    (_, indent, ending) => `${indent}''${ending}`
  );
  await writeFile(file, stripped);
}

async function minifyBundle(input, output) {
  const date = new Date()
    .toLocaleDateString('en-GB', {day: '2-digit', month: '2-digit', year: 'numeric'})
    .replaceAll('/', '-');

  await esbuild({
    banner: {js: `/*! exceljs-renewed (ExcelJS fork) ${date} */`},
    entryPoints: [resolve(input)],
    logLevel: 'warning',
    minify: true,
    outfile: resolve(output),
    platform: 'browser',
    sourcemap: 'linked',
    target: ['es2020'],
  });
}

await Promise.all([
  mkdir(buildDir, {recursive: true}),
  mkdir(distDir, {recursive: true}),
  mkdir(path.join(buildDir, 'web'), {recursive: true}),
]);

await transpileDirectory(resolve('lib'), path.join(buildDir, 'lib'));
await transpileFile(
  resolve('spec/browser/exceljs.spec.js'),
  path.join(buildDir, 'spec/browser/exceljs.spec.js')
);

await bundle('lib/exceljs.browser.js', 'dist/exceljs.js');
await stripUseStrict('dist/exceljs.js');
await minifyBundle('dist/exceljs.js', 'dist/exceljs.min.js');
await bundle('lib/exceljs.bare.js', 'dist/exceljs.bare.js');
await bundle('lib/exceljs.bare.js', 'dist/exceljs.bare.min.js', true);

await cp(path.join(buildDir, 'lib'), path.join(distDir, 'es5'), {recursive: true});
await copyFile(path.join(buildDir, 'lib/exceljs.nodejs.js'), path.join(distDir, 'es5/index.js'));
await copyFile(resolve('exceljs.d.ts'), path.join(distDir, 'es5/exceljs.d.ts'));
// generated compatibility copy: existing dist/es5/index.js consumers keep their types
await copyFile(resolve('exceljs.d.ts'), path.join(distDir, 'es5/index.d.ts'));
await copyFile(resolve('LICENSE'), path.join(distDir, 'LICENSE'));
await copyFile(
  path.join(buildDir, 'spec/browser/exceljs.spec.js'),
  path.join(buildDir, 'web/exceljs.spec.js')
);

console.log('Build completed.');
