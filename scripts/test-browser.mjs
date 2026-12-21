import {copyFile, mkdir, writeFile} from 'node:fs/promises';
import {createRequire} from 'node:module';
import path from 'node:path';
import {fileURLToPath, pathToFileURL} from 'node:url';
import puppeteer from 'puppeteer';

const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const webDir = path.join(root, 'build/web');
const jasmineEntry = require.resolve('jasmine-core');
const jasmineDir = path.join(path.dirname(jasmineEntry), 'jasmine-core');

await mkdir(webDir, {recursive: true});
await Promise.all(
  ['boot.js', 'jasmine.css', 'jasmine-html.js', 'jasmine.js'].map(file =>
    copyFile(path.join(jasmineDir, file), path.join(webDir, file))
  )
);

await writeFile(
  path.join(webDir, 'index.html'),
  `<!doctype html>
<html>
  <head>
    <meta charset="utf-8">
    <title>ExcelJS browser tests</title>
    <link rel="stylesheet" href="jasmine.css">
    <script src="jasmine.js"></script>
    <script src="jasmine-html.js"></script>
    <script src="boot.js"></script>
    <script src="../../dist/exceljs.js"></script>
    <script src="exceljs.spec.js"></script>
  </head>
  <body></body>
</html>
`
);

const browser = await puppeteer.launch({
  args: ['--no-sandbox', '--disable-setuid-sandbox'],
  headless: true,
});

try {
  const page = await browser.newPage();
  const consoleErrors = [];
  const pageErrors = [];
  page.on('console', message => {
    if (message.type() === 'error') {
      consoleErrors.push(message.text());
    }
  });
  page.on('pageerror', error => pageErrors.push(error));

  await page.goto(pathToFileURL(path.join(webDir, 'index.html')).href, {
    timeout: 120000,
    waitUntil: 'load',
  });
  await page.waitForFunction(
    () => {
      const overall = document.querySelector('.jasmine-overall-result');
      return (
        overall &&
        (overall.classList.contains('jasmine-passed') ||
          overall.classList.contains('jasmine-failed'))
      );
    },
    {timeout: 120000}
  );

  const result = await page.evaluate(() => {
    const overall = document.querySelector('.jasmine-overall-result');
    return {
      passed: overall.classList.contains('jasmine-passed'),
      report: document.body.innerText,
      summary: overall.textContent,
    };
  });

  if (pageErrors.length) {
    throw new Error(pageErrors.map(error => error.stack || error.message).join('\n'));
  }
  if (!result.passed) {
    throw new Error([...consoleErrors, result.report].join('\n'));
  }

  console.log(result.summary.trim());
} finally {
  await browser.close();
}
