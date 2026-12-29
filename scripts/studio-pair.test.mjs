import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { mkdir, mkdtemp, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { test } from 'node:test'
import { fileURLToPath } from 'node:url'
import { studioPair } from './studio-pair.mjs'

async function fixture(t) {
  const root = await mkdtemp(join(tmpdir(), 'docs-pair-'))
  t.after(() => rm(root, { recursive: true, force: true }))
  const put = async (name, text = 'fixture') => {
    const path = join(root, name)
    await mkdir(dirname(path), { recursive: true })
    await writeFile(path, text)
    return path
  }
  await put('studio-app/target/studio-app-1.0-SNAPSHOT.jar')
  for (const file of ['src/views/login/index.tsx', 'shared/auth.ts', 'package.json',
    'pnpm-lock.yaml', 'server/oauth.mjs', 'index.html', 'tsconfig.json', 'tsconfig.app.json',
    'tsconfig.node.json', 'public/docs-paper.svg']) await put('web-react/' + file)
  return { root, put }
}

test('Studio comparison tracks the selected jar, OAuth, login assets, TypeScript settings and shared sources', async t => {
  const { root, put } = await fixture(t)
  const script = fileURLToPath(new URL('./studio-pair.mjs', import.meta.url))
  const jar = await put('alternate.jar', 'alternate')
  const run = (...args) => execFileSync(process.execPath, [script, ...args], {
    env: { AGENTBUFF_STUDIO_DIR: root, STUDIO_TEST_JAR: jar }, encoding: 'utf8', stdio: 'pipe',
  })
  const record = run()
  const baseline = await put('record.json', record)
  const pair = JSON.parse(record)
  assert.notEqual(pair.jar, (await studioPair(root)).jar)
  assert.ok(Object.values(pair).every(value => /^[0-9a-f]{64}$/.test(value)))
  await put('web-react/.env', 'ignored')
  await put('data/office-dev/unused.json', 'ignored')
  run('--check', baseline)
  for (const file of ['alternate.jar', 'web-react/server/oauth.mjs', 'web-react/src/views/login/index.tsx',
    'web-react/pnpm-lock.yaml', 'web-react/shared/auth.ts', 'web-react/tsconfig.json',
    'web-react/tsconfig.app.json', 'web-react/tsconfig.node.json', 'web-react/public/docs-paper.svg']) {
    await put(file, 'changed')
    assert.throws(() => run('--check', baseline), /联调输入已变化/)
    await put(file, file === 'alternate.jar' ? 'alternate' : 'fixture')
  }
  run('--check', baseline)
})

test('Studio comparison fails closed on missing or linked inputs', async t => {
  const { root } = await fixture(t)
  await assert.rejects(studioPair(root, join(root, 'missing.jar')), { code: 'ENOENT' })
  await symlink(join(root, 'data'), join(root, 'web-react/src/linked'))
  await assert.rejects(studioPair(root), /symlink/)
})
