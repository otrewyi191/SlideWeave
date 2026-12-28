'use strict';

const { createHash } = require('node:crypto');
const fs = require('node:fs/promises');
const path = require('node:path');
const Zip = require('jszip');

const root = path.resolve(__dirname, '..');
const dist = path.join(root, 'dist');
// Keep local decks, credentials and development files out of the installable skill.
const files = [
  'SKILL.md', 'README.md', 'agents/openai.yaml',
  'package.json', 'package-lock.json',
  'examples/brief.md', 'examples/coffee.json', 'examples/cover.jpg', 'examples/shop.jpg',
  'reference/editorial.md', 'reference/format.md', 'reference/research.md',
  'scripts/check.py', 'scripts/render.py', 'scripts/charts.cjs', 'scripts/deck.cjs', 'scripts/layout.cjs',
  'scripts/package.cjs', 'scripts/profile.py', 'scripts/test.cjs', 'scripts/test_check.py',
];

async function main() {
  const zip = new Zip();
  for (const file of files) {
    const filename = path.join(root, file);
    if (await fs.realpath(filename) !== filename) throw Error('不打包链接文件 ' + file);
    const data = await fs.readFile(filename);
    if (!data.length) throw Error('文件为空 ' + file);
    if (file === 'SKILL.md') {
      const header = data.toString('utf8').replace(/\r\n/g, '\n').split(/^---$/m);
      if (header[0] || !header[2]?.trim() || !/^name: slideweave$/m.test(header[1]) ||
          !/^description: \S/m.test(header[1])) {
        throw Error('请检查 SKILL.md 的名称、描述和正文');
      }
    }
    zip.file('slideweave/' + file, data, {
      createFolders: false,
      date: new Date('2000-01-01T00:00:00Z'),
    });
  }

  const bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  const digest = createHash('sha256').update(bytes).digest('hex');
  await fs.mkdir(dist, { recursive: true });
  await fs.writeFile(path.join(dist, 'slideweave.zip'), bytes);
  await fs.writeFile(path.join(dist, 'slideweave.zip.sha256'), digest + '  slideweave.zip\n');
  console.log(`dist/slideweave.zip  (${files.length} 个文件)\nSHA-256  ${digest}`);
}

main().catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});
