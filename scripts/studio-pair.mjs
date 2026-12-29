// Capture only the local inputs used by the two disposable Studio tests.
// No network, access tokens, Git metadata or absolute paths in the record.
import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { lstat, readFile, readdir } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

async function sha256(path) {
  if (!(await lstat(path)).isFile()) throw new Error('Expected a regular file')
  const hash = createHash('sha256')
  for await (const chunk of createReadStream(path)) hash.update(chunk)
  return hash.digest('hex')
}

async function frontend(root, directory, hash) {
  const items = await readdir(join(root, directory), { withFileTypes: true })
  for (const item of items.sort((a, b) => a.name < b.name ? -1 : a.name > b.name ? 1 : 0)) {
    const name = directory + '/' + item.name
    if (item.isSymbolicLink()) throw new Error('Unexpected frontend symlink')
    if (item.isDirectory()) await frontend(root, name, hash)
    else if (/\.(?:[cm]?[jt]sx?|css|scss|json|svg|html)$/.test(name))
      hash.update(name).update('\0').update(await sha256(join(root, name)))
  }
}

export async function studioPair(studio, jar) {
  const web = join(studio, 'web-react')
  const inputs = {
    jar: await sha256(jar || join(studio, 'studio-app/target/studio-app-1.0-SNAPSHOT.jar')),
    oauth: await sha256(join(web, 'server/oauth.mjs')),
    package: await sha256(join(web, 'package.json')),
    lock: await sha256(join(web, 'pnpm-lock.yaml')),
    index: await sha256(join(web, 'index.html')),
    // Vite reads JSX settings even when its own config is disabled.
    tsconfig: await sha256(join(web, 'tsconfig.json')),
    appConfig: await sha256(join(web, 'tsconfig.app.json')),
    nodeConfig: await sha256(join(web, 'tsconfig.node.json')),
    loginImage: await sha256(join(web, 'public/docs-paper.svg')),
    login: await sha256(join(web, 'src/views/login/index.tsx')),
  }
  const hash = createHash('sha256')
  for (const directory of ['src', 'shared']) await frontend(web, directory, hash)
  return { ...inputs, frontend: hash.digest('hex') }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2)
  if (args.length && (args.length !== 2 || args[0] !== '--check'))
    throw new Error('Usage: node scripts/studio-pair.mjs [--check studio-pair.json]')
  const pair = await studioPair(process.env.AGENTBUFF_STUDIO_DIR || '../agentbuff-studio', process.env.STUDIO_TEST_JAR)
  const record = JSON.stringify(pair, null, 2) + '\n'
  if (!args.length) process.stdout.write(record)
  else if (record !== await readFile(args[1], 'utf8')) throw new Error('Studio 联调输入已变化，请重新核对版本')
  else console.log('Studio 联调输入一致')
}
