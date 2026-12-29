// Additional real-launcher drill for test-studio-directory.mjs. Use only local,
// verified builds. Every start gets fresh session keys and a disposable H2 roster.
import assert from 'node:assert/strict'
import { once } from 'node:events'
import { cp } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { join, resolve } from 'node:path'
import { setTimeout as sleep } from 'node:timers/promises'

export async function packageDrill({ work, studio, office, output, launch, login, send, freePort, sync }) {
  const { chromium, expect } = createRequire(new URL('../web/package.json', import.meta.url))('@playwright/test')
  const previous = resolve(process.env.OO_TEST_PREVIOUS_BUNDLE)
  const oldLauncher = resolve(process.env.OO_TEST_PREVIOUS_SOURCE, 'scripts/start-office-sso.sh')
  const candidate = resolve(process.env.OO_TEST_OFFICE_PACKAGE, 'start.command')
  const original = join(work, 'old')
  const upgraded = join(work, 'upgraded')
  const rollback = join(work, 'rollback')
  const list = office + '/api/artifacts'
  const browser = await chromium.launch()
  let lastSession, id

  async function run(data, upgrade, check) {
    await sync()
    const port = new URL(office).port
    const apiPort = String(await freePort())
    assert.notEqual(apiPort, port)
    const child = launch(upgrade ? candidate : 'bash', upgrade ? [] : [oldLauncher, '--no-build'], {
      OFFICE_PORT: port, OFFICE_API_PORT: apiPort, STUDIO_PUBLIC_ORIGIN: studio,
      OFFICE_DATA_DIR: data, OFFICE_DIRECTORY_FILE: output, OFFICE_DIRECTORY_MEMBERS_ONLY: '1',
      OFFICE_DIRECTORY_REFRESH_SECONDS: '1', OFFICE_DIRECTORY_MAX_AGE_SECONDS: '120',
      OFFICE_WPS_PASTE: '0', // Never touch the system clipboard in this drill.
      ...(!upgrade && { OO_SERVER_BIN: join(previous, 'oo-server'), OFFICE_DIST: join(previous, 'dist') }),
    })
    child.stdout.resume()
    const stopped = once(child, 'exit')
    try {
      let available = false
      for (let i = 0; i < 360 && child.exitCode === null; i++) {
        if (await send(list).then(r => r.status === 401).catch(() => false)) {
          available = true
          break
        }
        await sleep(250)
      }
      assert.ok(available && child.exitCode === null, 'standalone gateway did not start')
      if (lastSession) assert.equal((await send(list, { headers: lastSession })).status, 401)
      const headers = await login('owner')
      lastSession = headers
      assert.equal((await send(list, { headers: await login('outsider') })).status, 403)
      if (!id) {
        const res = await send(list, { method: 'POST', headers,
          body: JSON.stringify({ kind: 'document', title: '切换回退验收' }) })
        assert.equal(res.status, 201)
        id = (await res.json()).id
      }
      const snapshot = async () => {
        const response = await send(list + '/' + id + '/snapshot', { headers })
        assert.equal(response.status, 200)
        return (await response.json()).artifact
      }
      const context = await browser.newContext({ serviceWorkers: 'block' })
      try {
        await context.route('**/*', route => [office, studio].includes(new URL(route.request().url()).origin)
          ? route.continue() : route.abort())
        const [name, value] = headers.cookie.split('=')
        await context.addCookies([{ name, value, url: office, httpOnly: true }])
        const page = await context.newPage()
        const target = office + '/?doc=' + id
        await page.goto(target)
        const row = page.locator('.block-row__content').first()
        await expect(row).toBeVisible({ timeout: 20000 })
        const append = async (text, expected) => {
          const before = await snapshot()
          await row.click()
          await page.keyboard.press('ControlOrMeta+End')
          await page.keyboard.type(text)
          await expect(row).toHaveText(expected)
          await expect(page.locator('.editor__status')).toHaveText('所有更改已保存', { timeout: 15000 })
          const after = await snapshot()
          assert.equal(after.revision, before.revision + 1)
          await page.reload()
          await expect(row).toHaveText(expected)
          return after
        }
        return await check({ row, snapshot, append })
      } finally { await context.close() }
    } finally {
      if (child.exitCode === null && !child.signalCode) child.kill('SIGTERM')
      const timer = setTimeout(() => child.kill('SIGKILL'), 12000)
      try { await stopped } finally { clearTimeout(timer) }
      assert.equal(await send(list).then(() => true, () => false), false)
      assert.equal(await send('http://127.0.0.1:' + apiPort + '/api/health').then(() => true, () => false), false)
    }
  }

  try {
    const before = await run(original, false, ({ append }) => append('before', 'before'))
    await cp(original, upgraded, { recursive: true })
    const after = await run(upgraded, true, async ({ row, snapshot, append }) => {
      assert.deepEqual(await snapshot(), before)
      await expect(row).toHaveText('before')
      return append('-after', 'before-after')
    })
    await run(upgraded, true, async ({ row, snapshot }) => {
      assert.deepEqual(await snapshot(), after)
      await expect(row).toHaveText('before-after')
    })
    await cp(original, rollback, { recursive: true })
    await run(rollback, false, async ({ row, snapshot }) => {
      assert.deepEqual(await snapshot(), before)
      await expect(row).toHaveText('before')
    })
  } finally { await browser.close() }
}
