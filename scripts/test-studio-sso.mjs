// Run against disposable loopback services with the adjacent Studio checkout and a built editor.
import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import { randomBytes } from 'node:crypto'
import { once } from 'node:events'
import { createRequire } from 'node:module'
import { mkdtemp, rename, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { spawn } from 'node:child_process'
import { setTimeout as sleep } from 'node:timers/promises'
import { test } from 'node:test'
import { pathToFileURL } from 'node:url'
import { officeGateway } from '../web/scripts/office-oauth.mjs'

const directory = process.env.AGENTBUFF_STUDIO_DIR || '../agentbuff-studio'
const { studioOAuth } = await import(pathToFileURL(join(directory, 'web-react/server/oauth.mjs')))
const send = (url, init) => fetch(url, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10000) })
async function listen(server, t, port = 0) {
  server.listen(port, '127.0.0.1')
  await once(server, 'listening')
  t.after(() => server.close())
  return 'http://127.0.0.1:' + server.address().port
}
async function freePort(t) {
  const server = createServer()
  const port = Number(new URL(await listen(server, t)).port)
  await new Promise(resolve => server.close(resolve))
  return port
}

test('Studio OAuth2 → Office authenticated gateway → private artifact storage', async t => {
  const secret = randomBytes(32).toString('hex')
  const work = await mkdtemp(join(tmpdir(), 'ab-office-'))
  const roster = join(work, 'directory.json')
  const publish = async team => {
    const entry = (id, departmentId) => ({
      userId: 'studio-' + id, displayName: '成员' + id, organizationId: 'org', organizationName: 'Org',
      departmentId, departmentName: departmentId,
    })
    const rows = [entry(73, 'design'), ...[41, 74, 75, 76, 77, 78, 390, 969, 1401, 1403, 1404].map(id => entry(id, 'hr'))]
    if (team) rows.push(entry(42, team))
    await writeFile(roster + '.next', JSON.stringify(rows))
    await rename(roster + '.next', roster)
  }
  if (process.env.OO_TEST_DIRECTORY === '1') await publish('design')
  const bind = '127.0.0.1:' + await freePort(t)
  const backend = 'http://' + bind
  const proc = spawn(process.env.OO_SERVER_BIN || './target/debug/oo-server', [], {
    env: { PATH: process.env.PATH, OO_DATA_DIR: work, OO_BIND: bind, OO_STUDIO_SECRET: secret,
      ...(process.env.OO_TEST_DIRECTORY === '1' && {
        OO_DIRECTORY_FILE: roster, OO_DIRECTORY_MEMBERS_ONLY: '1', OO_DIRECTORY_REFRESH_SECONDS: '1',
      }),
    },
  })
  t.after(async () => {
    if (proc.exitCode === null && !proc.signalCode) {
      proc.kill()
      await once(proc, 'exit')
    }
    await rm(work, { recursive: true, force: true })
  })
  for (let i = 0; i < 100; i++) {
    if (await send(backend + '/api/health').then(r => r.ok).catch(() => false)) break
    await sleep(100)
  }
  assert.equal((await send(backend + '/api/artifacts')).status, 401)
  const accounts = new Map([['first', 41], ['second', 42]])
  const password = randomBytes(24).toString('hex')
  const api = await listen(createServer(async (req, res) => {
    res.setHeader('content-type', 'application/json')
    if (req.method === 'POST' && req.url === '/api/auth/login') {
      let body = ''
      for await (const chunk of req) body += chunk
      const form = JSON.parse(body)
      const id = form.username === 'writer' ? 73 : form.username === 'editor' ? 74 : null
      if (!id || form.password !== password) {
        return res.end(JSON.stringify({ code: 401 }))
      }
      const token = randomBytes(24).toString('hex')
      accounts.set(token, id)
      return res.end(JSON.stringify({ code: 0, data: { token, user: { id, username: form.username } } }))
    }
    const id = accounts.get(req.headers.satoken)
    if (id && req.method === 'POST' && req.url === '/api/auth/logout') {
      accounts.delete(req.headers.satoken)
      return res.end(JSON.stringify({ code: 0 }))
    }
    res.end(JSON.stringify(req.url === '/api/auth/me' && id ? { code: 0, data: { id, username: 'person' + id } } : { code: 401 }))
  }), t)
  const officePort = await freePort(t)
  const office = 'http://127.0.0.1:' + officePort
  const issuer = createServer()
  const studio = await listen(issuer, t)
  const oauth = studioOAuth({ office, studio, api })
  let frontend
  let unavailable = false
  let holdNextCheck
  issuer.on('request', async (req, res) => {
    if (holdNextCheck && req.url === '/api/oauth2/userinfo') {
      const held = holdNextCheck
      holdNextCheck = undefined
      held.started.resolve()
      await held.release.promise
    }
    if (unavailable && req.url === '/api/oauth2/userinfo') {
      res.writeHead(503)
      return res.end()
    }
    oauth(req, res, () => {
      if (frontend) return frontend.middlewares(req, res)
      res.writeHead(404)
      res.end()
    })
  })
  const pasteCalls = []
  let duringRead
  const readWps = async digest => {
    pasteCalls.push(digest)
    await duringRead?.()
    return digest === 'a'.repeat(64) ? Buffer.from('<p>sample</p>') : null
  }
  await listen(officeGateway({ office, studio, backend, secret, readWps, dist: process.env.OFFICE_DIST }), t, officePort)
  const list = office + '/api/artifacts'
  const streamMarkers = new WeakMap()
  const login = async satoken => {
    const start = await send(office + '/?doc=example')
    assert.equal(start.status, 303)
    const flow = start.headers.get('set-cookie').split(';')[0]
    const params = new URL(start.headers.get('location')).searchParams
    const authorize = overrides => send(studio + '/api/oauth2/authorize', {
      method: 'POST', headers: { origin: studio, satoken }, body: new URLSearchParams({ ...Object.fromEntries(params), ...overrides }),
    })
    assert.equal((await authorize({ redirect_uri: office + '/other' })).status, 400)
    assert.equal((await authorize({ code_challenge_method: 'plain' })).status, 400)
    const grant = await authorize({})
    assert.equal(grant.status, 200, 'Studio authorization')
    const { redirect } = await grant.json()
    const callback = new URL(redirect)
    assert.equal(callback.searchParams.has('access_token'), false)
    assert.equal((await send(redirect)).status, 400)
    const wrong = new URL(redirect)
    wrong.searchParams.set('state', 'unrelated')
    const options = { headers: { cookie: flow } }
    assert.equal((await send(wrong, options)).status, 400)
    const done = await send(redirect, options)
    assert.equal(done.status, 303, 'token exchange')
    assert.equal(done.headers.get('location'), '/?doc=example')
    assert.equal((await send(redirect, options)).status, 400)
    const cookie = done.headers.getSetCookie().at(-1)
    assert.match(cookie, /HttpOnly; SameSite=Lax/)
    const session = cookie.split(';')[0]
    const html = await (await send(office, { headers: { cookie: session } })).text()
    const info = JSON.parse(decodeURIComponent(html.match(/name="office-session" content="([^"]+)"/)[1]))
    assert.equal(info.name, 'person' + accounts.get(satoken))
    const headers = { cookie: session, 'x-office-context': info.context }
    assert.ok(info.stream && info.stream !== info.context)
    streamMarkers.set(headers, info.stream)
    return headers
  }
  assert.equal((await send(list)).status, 401)
  const first = await login('first')
  const create = headers => send(list, { method: 'POST', headers: { origin: office, 'content-type': 'application/json', ...headers },
    body: JSON.stringify({ kind: 'document', title: 'OAuth verification' }) })
  assert.equal((await create({ ...first, origin: studio })).status, 403)
  assert.equal((await create({ ...first, 'x-studio-user': '42' })).status, 403)
  const file = await create(first)
  assert.equal(file.ok, true)
  const sample = await file.json()
  assert.equal(sample.ownerId, 'studio-41')
  if (process.env.OO_TEST_EMBED_ORIGIN) {
    const { verifyEmbed } = await import('../web/scripts/test-studio-embed.mjs')
    await verifyEmbed(t, {
      origin: process.env.OO_TEST_EMBED_ORIGIN, dist: process.env.OFFICE_DIST, id: sample.id,
      request: path => send(path === '/capabilities' ? office + '/api/capabilities' : list + '/' + sample.id + path, {headers:first}),
    })
  }
  const chooser = await send(office + '/login', { headers: first })
  assert.equal(new URL(chooser.headers.get('location')).searchParams.get('prompt'), 'login')
  assert.equal((await send(list, { headers: first })).status, 200, 'opening the login page keeps the current session')
  const second = await login('second')
  const paste = (extra = {}, body) => send(office + '/api/local/wps-paste', {
    method: 'POST', body,
    headers: { ...first, origin: office, 'sec-fetch-site': 'same-origin', 'x-office-paste-sha256': 'a'.repeat(64),
      'x-office-paste-document': sample.id, ...extra },
  })
  await t.test('local paste only accepts the current same-origin session and a copy digest', async () => {
    const path = office + '/api/local/wps-paste'
    const headers = { ...first, origin: office, 'sec-fetch-site': 'same-origin', 'x-office-paste-sha256': 'a'.repeat(64) }
    assert.equal((await send(path, { headers })).status, 403)
    assert.equal((await paste({ cookie: '' })).status, 401)
    assert.equal((await paste({ cookie: second.cookie })).status, 401)
    assert.equal((await paste({ origin: studio })).status, 403)
    assert.equal((await paste({ 'sec-fetch-site': 'cross-site' })).status, 403)
    assert.equal((await paste({ 'x-forwarded-for': '192.0.2.1' })).status, 403)
    assert.equal((await paste({ 'x-office-paste-sha256': 'file:///test' })).status, 400)
    assert.equal((await paste({}, 'no clipboard body')).status, 400)
    assert.equal((await paste({ 'x-office-paste-document': '' })).status, 400)
    assert.equal((await paste({ 'x-office-paste-document': '../other' })).status, 400)
    assert.equal((await paste(second)).status, 403)
    assert.deepEqual(pasteCalls, [])
    assert.equal((await paste({ 'x-office-paste-sha256': 'b'.repeat(64) })).status, 409)
    const result = await paste()
    assert.equal(result.status, 200)
    assert.match(result.headers.get('cache-control'), /no-store/)
    assert.match(result.headers.get('content-type'), /^text\/plain/)
    assert.equal(await result.text(), '<p>sample</p>')
    assert.deepEqual(pasteCalls, ['b'.repeat(64), 'a'.repeat(64)])
  })
  const files = async headers => (await (await send(list, { headers })).json()).artifacts
  assert.equal((await files(first)).length, 1)
  assert.equal((await files(second)).length, 0)
  assert.equal((await create({ ...first, cookie: second.cookie })).status, 401)
  const openStream = async (id, headers) => {
    const response = await send(list + '/' + id + '/event-stream', { headers })
    assert.equal(response.status, 200)
    assert.match(response.headers.get('content-type'), /^text\/event-stream/)
    const reader = response.body.getReader()
    assert.equal((await reader.read()).done, false)
    return async () => {
      while (!(await reader.read()).done) { /* bounded by the request timeout */ }
    }
  }
  const owned = await (await create(second)).json()
  await t.test('EventSource reconnects stay bound to the login that opened the tab', async () => {
    const stream = list + '/' + owned.id + '/event-stream?sinceRevision=1'
    const original = streamMarkers.get(first)
    const current = streamMarkers.get(second)
    const headers = { cookie: second.cookie }
    assert.notEqual(original, current)
    for (const query of ['', '&officeStream=' + original, '&officeStream=' + current + '&officeStream=' + original]) {
      assert.equal((await send(stream + query, { headers })).status, 401)
    }
    assert.equal((await create({ ...headers, 'x-office-context': current })).status, 401)
    const active = await send(stream + '&officeStream=' + current, { headers })
    assert.equal(active.status, 200)
    assert.match(active.headers.get('content-type'), /^text\/event-stream/)
    await active.body.cancel()
  })
  if (process.env.OO_TEST_DIRECTORY === '1') {
    await t.test('the same OAuth session follows transfers, directory removal and return', async () => {
      const root = list + '/' + sample.id
      const put = async (path, body) => {
        const response = await send(root + path, { method: 'PUT',
          headers: { ...first, origin: office, 'content-type': 'application/json' }, body: JSON.stringify(body) })
        assert.equal(response.ok, true, path + ' ' + response.status)
      }
      const access = async (expected, status = 200) => {
        for (let i = 0; i < 50; i++) {
          const response = await send(root + '/access', { headers: second })
          if (response.status === status && (status === 403 || (await response.json()).role === expected)) return
          await sleep(150)
        }
        assert.fail('Expected access ' + (expected ?? status))
      }
      await put('/organization', { organizationId: 'org', departmentId: 'design', expectedRole: 'none', role: 'editor' })
      await access('editor')
      const translate = () => send(office + '/api/translate', {
        method: 'POST', headers: { ...second, origin: office, 'content-type': 'application/json' },
        body: JSON.stringify({ text: 'Hello', sourceLang: 'en', targetLang: 'en' }),
      })
      assert.equal((await translate()).status, 200)
      const transferred = await openStream(sample.id, second)
      assert.equal((await paste(second)).status, 200)
      duringRead = async () => {
        await publish('hr')
        await transferred()
        await access(null, 403)
      }
      try {
        const response = await paste(second)
        assert.equal(response.status, 403)
        assert.equal(await response.text(), '')
      } finally { duringRead = undefined }
      const count = pasteCalls.length
      await access(null, 403)
      assert.equal((await paste(second)).status, 403)
      await put('/collaborators/studio-42', { role: 'viewer' })
      await access('viewer')
      assert.equal((await paste(second)).status, 403)
      const removed = await openStream(owned.id, second)
      await publish(null)
      await removed()
      for (const path of ['', '/' + owned.id + '/snapshot', '/' + sample.id + '/snapshot', '/' + sample.id + '/export/docx']) {
        assert.equal((await send(list + path, { headers: second })).status, 403, path)
      }
      assert.equal((await create(second)).status, 403)
      assert.equal((await paste({ ...second, 'x-office-paste-document': owned.id })).status, 403)
      assert.equal(pasteCalls.length, count)
      assert.equal((await translate()).status, 403)
      assert.equal((await send(root + '/snapshot', { headers: first })).status, 200)
      await publish('hr')
      await access('viewer')
      assert.equal((await translate()).status, 200)
      assert.equal((await send(list + '/' + owned.id + '/snapshot', { headers: second })).status, 200)
    })
  }
  await t.test('a Studio outage during paste withholds the conversion and stops the stream without logging out', async () => {
    const closed = await openStream(sample.id, first)
    duringRead = () => { unavailable = true }
    try {
      const failed = await paste()
      assert.equal(failed.status, 503)
      assert.doesNotMatch(await failed.text(), /sample/)
    } finally {
      unavailable = false
      duringRead = undefined
    }
    await closed()
    assert.equal((await paste()).status, 200)
  })
  await t.test('an unavailable Studio check closes all streams for that session and allows recovery', async () => {
    const streams = await Promise.all([openStream(sample.id, first), openStream(sample.id, first)])
    unavailable = true
    try {
      assert.equal((await send(list, { headers: first })).status, 503)
    } finally {
      unavailable = false
    }
    // Studio is already healthy by the next periodic poll. Both responses must
    // have been ended by the failed check, without logging the account out.
    await Promise.all(streams.map(closed => closed()))
    assert.equal((await send(list, { headers: first })).status, 200)
    assert.equal((await send(list, { headers: second })).status, 200)
  })
  await t.test('a late identity response cannot restart a stream after an outage', async () => {
    const held = { started: Promise.withResolvers(), release: Promise.withResolvers() }
    holdNextCheck = held
    const pending = send(list + '/' + sample.id + '/event-stream', { headers: first })
    try {
      await Promise.race([held.started.promise, pending.then(() => assert.fail('Expected a pending Studio check'))])
      unavailable = true
      assert.equal((await send(list, { headers: first })).status, 503)
    } finally {
      holdNextCheck = undefined
      unavailable = false
      held.release.resolve()
    }
    assert.equal((await pending).status, 503)
    assert.equal((await send(list, { headers: first })).status, 200)
  })
  await t.test('Studio identity revocation ends an already open event stream without a new request', async () => {
    const closed = await openStream(sample.id, first)
    accounts.delete('first')
    await closed()
    assert.equal((await send(list, { headers: first })).status, 401)
  })
  const logout = (headers, scope, origin = office) => send(office + '/oauth/logout', {
    method: 'POST', headers: { cookie: headers.cookie, origin },
    body: new URLSearchParams({ context: headers['x-office-context'], scope }),
  })
  assert.equal((await logout(second, 'studio', studio)).status, 403)
  assert.equal((await logout({ ...first, cookie: second.cookie }, 'studio')).status, 409)
  const closed = await openStream(owned.id, second)
  const local = await logout(second, 'office')
  await closed()
  assert.equal(local.status, 303)
  assert.equal(accounts.has('second'), true)
  assert.equal((await send(list, { headers: second })).status, 401)
  const cookie = local.headers.getSetCookie().at(-1).split(';')[0]
  const landing = await send(office + '/?doc=example', { headers: { cookie } })
  assert.equal(landing.status, 303)
  const loginUrl = new URL(landing.headers.get('location'))
  assert.equal(loginUrl.origin, studio)
  assert.equal(loginUrl.searchParams.get('prompt'), 'login')
  assert.equal(loginUrl.searchParams.get('logout'), 'office')
  assert.equal(loginUrl.searchParams.has('doc'), false)
  assert.equal((await send(office + '/oauth/login', { method: 'POST', headers: { origin: office } })).status, 404)
  const resumed = await login('second')
  const another = await login('second')
  const all = await logout(resumed, 'studio')
  assert.equal(all.status, 303)
  assert.equal(accounts.has('second'), false)
  assert.equal((await send(list, { headers: resumed })).status, 401)
  assert.equal((await send(list, { headers: another })).status, 401)

  if (process.env.OO_TEST_BROWSER === '1') {
    const { chromium, expect } = createRequire(new URL('../web/package.json', import.meta.url))('@playwright/test')
    // Render the actual Studio login route. Only its upstream identity API is simulated.
    const root = resolve(directory, 'web-react')
    const studioRequire = createRequire(join(root, 'package.json'))
    const { createServer: createViteServer } = await import(pathToFileURL(studioRequire.resolve('vite')))
    frontend = await createViteServer({
      root, configFile: false, cacheDir: join(work, 'vite'), envFile: false,
      optimizeDeps: { include: ['react/jsx-dev-runtime'] },
      resolve: { alias: { '@': join(root, 'src') } },
      server: { middlewareMode: true, hmr: false, ws: false, watch: null, proxy: { '/api/auth': api } },
    })
    t.after(() => frontend.close())
    const browser = await chromium.launch()
    t.after(() => browser.close())
    await t.test('three Studio accounts compose, cancel and merge Chinese revisions with original identities', async () => {
      const { verifyStudioReview } = await import('../web/scripts/test-studio-review.mjs')
      accounts.set('author', 41)
      accounts.set('reviewer', 42)
      accounts.set('second-reviewer', 73)
      const owner = await login('author')
      const editor = await login('reviewer')
      const artifact = await create(owner)
      assert.equal(artifact.ok, true)
      const { id } = await artifact.json()
      const root = list + '/' + id
      const grant = await send(root + '/collaborators/studio-42', {
        method: 'PUT', headers: { ...owner, origin: office, 'content-type': 'application/json' },
        body: JSON.stringify({ role: 'editor' }),
      })
      assert.equal(grant.ok, true)
      const peer = await login('second-reviewer')
      const added = await send(root + '/collaborators/studio-73', {
        method: 'PUT', headers: { ...owner, origin: office, 'content-type': 'application/json' },
        body: JSON.stringify({ role: 'editor' }),
      })
      assert.equal(added.ok, true)
      await verifyStudioReview({ browser, expect, office, owner, editor, peer, url: office + '/?doc=' + id,
        read: async path => {
          const response = await send(root + path, { headers: owner })
          assert.equal(response.status, 200)
          return response.json()
        },
      })
    })
    await t.test('Studio password login, validation, deep link and explicit SSO after logout', async () => {
      const page = await browser.newPage({ viewport: { width: 1024, height: 760 } })
      const button = name => page.getByRole('button', { name, exact: true })
      const username = page.getByLabel('账号', { exact: true })
      const secretField = page.getByLabel('密码', { exact: true })
      const target = office + '/?folder=root'
      await page.goto(target)
      await expect(username).toBeVisible({ timeout: 45000 })
      assert.equal(new URL(page.url()).origin, studio)
      await expect(button('登录')).toHaveCSS('color', 'rgb(255, 255, 255)')
      await expect(page.locator('img[src="/docs-paper.svg"]')).toBeVisible()
      await username.fill('writer')
      await secretField.fill('wrong')
      await button('显示密码').click()
      await expect(secretField).toHaveAttribute('type', 'text')
      await button('隐藏密码').click()
      await secretField.press('Enter')
      await expect(page.getByRole('alert')).toContainText('账号或密码错误')
      await expect(username).toHaveValue('writer')
      await secretField.fill(password)
      const submission = page.waitForRequest(req => req.url() === studio + '/api/auth/login' && req.method() === 'POST')
      await button('登录').click()
      await submission
      const avatar = button('账号菜单，person73')
      await expect(avatar).toBeVisible({ timeout: 15000 })
      assert.equal(page.url(), target)
      await avatar.click()
      await button('退出登录').click()
      await button('仅退出 Office').click()
      await expect(button('使用当前 Studio 账号继续')).toBeVisible()
      await page.reload()
      await expect(username).toBeVisible()
      await button('使用当前 Studio 账号继续').click()
      await expect(avatar).toBeVisible()
      await page.goto(office + '/login')
      await username.fill('editor')
      await secretField.fill(password)
      await button('登录').click()
      const switched = button('账号菜单，person74')
      await expect(switched).toBeVisible()
      await switched.click()
      await button('退出登录').click()
      await button('退出 Office 和 Studio').click()
      await expect(username).toBeVisible()
      await expect(button('使用当前 Studio 账号继续')).toHaveCount(0)
      assert.equal([...accounts.values()].includes(74), false)
      await page.close()
    })
    if (process.env.OO_TEST_DIRECTORY === '1') {
      await t.test('the visible workspace drops file names, folder contents and search results on removal', async () => {
        const account = 'workspace-browser'
        accounts.set(account, 42)
        const session = await login(account)
        const [name, value] = session.cookie.split('=')
        const context = await browser.newContext()
        try {
          await context.addCookies([{ name, value, url: office, httpOnly: true }])
          const pages = await Promise.all(['/', '/?folder=root'].map(async path => {
            const page = await context.newPage()
            await page.clock.install()
            await page.goto(office + path)
            await expect(page.getByText('OAuth verification', { exact:true }).first()).toBeVisible()
            return page
          }))
          await pages[0].getByRole('button', { name:'高级搜索', exact:true }).click()
          const search = pages[0].getByRole('dialog', { name:'高级搜索' })
          await search.getByLabel('搜索关键词').fill('OAuth')
          await expect(search).toContainText('verification')
          await publish(null)
          await expect.poll(async () => (await send(list, { headers: session })).status, { timeout:10000 }).toBe(403)
          for (const page of pages) {
            await page.bringToFront()
            await page.clock.fastForward(31000)
            await expect(page.locator('.viewer-error')).toContainText('工作区')
            await expect(page.locator('body')).not.toContainText('OAuth verification')
            await expect(page.getByRole('dialog')).toHaveCount(0)
          }
          await publish('hr')
          await expect.poll(async () => (await send(list, { headers: session })).status, { timeout:10000 }).toBe(200)
          await pages[1].getByRole('button',{name:'重新核对'}).click()
          await expect(pages[1].getByText('OAuth verification',{exact:true}).first()).toBeVisible()
        } finally {
          await context.close()
          await publish('hr')
          accounts.delete(account)
        }
      })
      await t.test('a directory removal clears the open document and blocks writes under the original cookie', async () => {
        const account = 'directory-browser'
        accounts.set(account, 42)
        const session = await login(account)
        const [name, value] = session.cookie.split('=')
        const context = await browser.newContext()
        const page = await context.newPage()
        try {
          await context.addCookies([{ name, value, url: office, httpOnly: true }])
          const connected = page.waitForResponse(res => new URL(res.url()).pathname.endsWith('/event-stream') && res.ok())
          await page.goto(office + '/?doc=' + owned.id)
          const stream = new URL((await connected).url())
          assert.equal(stream.searchParams.get('officeStream'), streamMarkers.get(session))
          assert.equal(stream.href.includes(session['x-office-context']), false)
          const body = page.locator('.block-row__content[contenteditable="true"]').first()
          await expect(body).toBeVisible({ timeout: 30000 })
          await body.click()
          const saved = page.waitForResponse(res => res.url().endsWith('/transactions') && res.ok())
          await page.keyboard.insertText('仅对在职成员可见')
          await saved
          const shared = await page.context().newPage()
          const subscribed = shared.waitForResponse(res => new URL(res.url()).pathname.endsWith('/event-stream') && res.ok())
          await shared.goto(office + '/?doc=' + owned.id + '&shared=1')
          await subscribed
          await expect(shared.getByText('仅对在职成员可见')).toBeVisible()
          await publish(null)
          await expect.poll(async () => (await send(list, { headers: session })).status, { timeout: 10000 }).toBe(403)
          // The user stays in this tab. Revocation must not depend on switching
          // windows or on a subsequent edit, refresh, or reconnection.
          await expect(page.locator('.viewer-error')).toBeVisible({ timeout: 10000 })
          await expect(page.getByText('仅对在职成员可见')).toHaveCount(0)
          await expect(body).toHaveCount(0)
          await expect(shared.locator('.viewer-error')).toBeVisible({ timeout: 10000 })
          await expect(shared.getByText('仅对在职成员可见')).toHaveCount(0)
          await expect(shared.locator('.block-row__content')).toHaveCount(0)
          assert.equal((await create(session)).status, 403)
          assert.equal((await send(list + '/' + owned.id + '/snapshot', { headers: session })).status, 403)
        } finally {
          await context.close()
          await publish('hr')
          accounts.delete(account)
        }
      })
    }
    for (const shared of [false, true]) {
      await t.test('a directory outage during initial load can recover without reloading, shared link ' + shared, async () => {
        const account = 'initial-' + shared
        accounts.set(account, shared ? 78 : 77)
        const owner = await login(account)
        const { id } = await (await create(owner)).json()
        const [name, value] = owner.cookie.split('=')
        const page = await browser.newPage()
        try {
          await page.context().addCookies([{ name, value, url: office, httpOnly: true }])
          await page.route(new RegExp('/api/artifacts/' + id + '(?:/access)?$'), route =>
            route.fulfill({ status: 503, json: { code: 'directory_expired', error: '目录已过期' } }))
          await page.goto(office + '/?doc=' + id + (shared ? '&shared=1' : ''))
          const lock = page.getByRole('dialog', { name: '组织目录已过期' })
          await expect(lock).toBeVisible()
          await page.unrouteAll({ behavior: 'wait' })
          await lock.getByRole('button', { name: '重新核对' }).click()
          await expect(page.locator('.block-row__content[contenteditable="true"]').first()).toBeVisible()
          await expect(lock).toHaveCount(0)
        } finally { await page.close() }
      })
      await t.test('expired directory hides drafts until fresh authorization, shared link ' + shared, async () => {
        const account = 'stale-' + shared
        accounts.set(account, shared ? 78 : 77)
        const owner = await login(account)
        const { id } = await (await create(owner)).json()
        const [name, value] = owner.cookie.split('=')
        const page = await browser.newPage()
        try {
          await page.context().addCookies([{ name, value, url: office, httpOnly: true }])
          await page.goto(office + '/?doc=' + id + (shared ? '&shared=1' : ''))
          const body = page.locator('.block-row__content[contenteditable="true"]').first()
          await expect(body).toBeVisible({ timeout: 30000 })
          const unavailable = code => ({ status: 503, json: { code, error: code, retryable: true } })
          await page.route('**/transactions', route => route.fulfill(unavailable('database_busy')))
          const rejected = page.waitForResponse(res => res.url().endsWith('/transactions') && res.status() === 503)
          await body.click()
          const draft = '尚未同步的正文'
          await page.keyboard.insertText(draft)
          await rejected
          await expect(body).toBeVisible()
          await expect(body).toHaveText(draft)
          let code = 'directory_expired'
          await page.route('**/access', route => code ? route.fulfill(unavailable(code)) : route.continue())
          await page.evaluate(() => window.dispatchEvent(new Event('focus')))
          await expect(body).toBeHidden()
          const lock = page.getByRole('dialog', { name: '组织目录已过期' })
          await expect(lock).toBeVisible()
          await page.keyboard.press('Escape')
          const retry = lock.getByRole('button', { name: '重新核对' })
          code = 'database_busy'
          const failed = page.waitForResponse(res => res.url().endsWith('/access') && res.status() === 503)
          await retry.click()
          await failed
          await expect(body).toBeHidden()
          code = null
          await retry.click()
          await expect(body).toBeVisible()
          await expect(body).toHaveText(draft)
          await expect(lock).toHaveCount(0)
          const snapshot = await send(list + '/' + id + '/snapshot', { headers: owner })
          assert.equal(snapshot.status, 200)
          assert.equal((await snapshot.text()).includes(draft), false)
        } finally { await page.close() }
      })
      await t.test('session expiry preserves unsaved text on focus, shared link ' + shared, async () => {
        const account = shared ? 'shared-link' : 'direct-link'
        accounts.set(account, shared ? 76 : 75)
        const owner = await login(account)
        const { id } = await (await create(owner)).json()
        const [name, value] = owner.cookie.split('=')
        const page = await browser.newPage()
        try {
          await page.context().addCookies([{ name, value, url: office, httpOnly: true }])
          const target = office + '/?doc=' + id + (shared ? '&shared=1' : '')
          await page.goto(target)
          const body = page.locator('.block-row__content[contenteditable="true"]').first()
          await expect(body).toBeVisible({ timeout: 30000 })
          await body.click()
          const draft = '未提交的修改-' + id
          const rejected = page.waitForResponse(res => res.url().endsWith('/transactions') && res.status() === 401)
          accounts.delete(account)
          await page.keyboard.insertText(draft)
          await expect(body).toHaveText(draft)
          await rejected
          await page.evaluate(() => window.dispatchEvent(new Event('focus')))
          const alert = page.locator('.office-expired')
          await expect(alert).toContainText('请先复制未保存的内容')
          const response = page.waitForResponse(res => res.url().endsWith('/access') && res.status() === 401)
          await page.evaluate(() => window.dispatchEvent(new Event('online')))
          await response
          await expect(page.locator('.editor__status')).toContainText('有未保存的更改', { timeout: 12000 })
          await expect(body).toHaveText(draft)
          await expect(alert).toHaveCount(1)
          assert.equal(new URL(await alert.getByRole('link').getAttribute('href'), office).href, target)
          accounts.set(account, shared ? 76 : 75)
          const fresh = await login(account)
          const snapshot = await send(list + '/' + id + '/snapshot', { headers: fresh })
          assert.equal(snapshot.status, 200)
          assert.equal((await snapshot.text()).includes(draft), false)
        } finally { await page.close() }
      })
    }
    await t.test('only session expiry can keep a pending document mounted', async () => {
      for (const status of [401, 403, 404]) {
        const account = 'access-' + status
        accounts.set(account, status + 1000)
        const owner = await login(account)
        const { id } = await (await create(owner)).json()
        const [name, value] = owner.cookie.split('=')
        const page = await browser.newPage()
        try {
          await page.context().addCookies([{ name, value, url: office, httpOnly: true }])
          await page.goto(office + '/?doc=' + id)
          const body = page.locator('.block-row__content[contenteditable="true"]').first()
          await expect(body).toBeVisible({ timeout: 30000 })
          // With no pending changes, 401 must clear the document too.
          if (status !== 401) {
            await page.route('**/transactions', route => route.abort())
            await body.click()
            await page.keyboard.insertText('pending')
            await expect(body).toHaveText('pending')
          }
          await page.route('**/access', route => route.fulfill({ status, json: { error: 'access denied' } }))
          await page.evaluate(() => window.dispatchEvent(new Event('focus')))
          await expect(page.locator('.viewer-error')).toContainText('access denied')
          await expect(body).toHaveCount(0)
        } finally { await page.close() }
      }
    })
    for (const [width, global] of [[969, false], [390, true]]) {
      await t.test('account menu and logout at width ' + width, async () => {
        const account = 'browser' + width
        accounts.set(account, width)
        const session = await login(account)
        const [name, value] = session.cookie.split('=')
        const page = await browser.newPage({ viewport: { width, height: 740 } })
        await page.context().addCookies([{ name, value, url: office, httpOnly: true }])
        await page.goto(office)
        const button = name => page.getByRole('button', { name, exact: true })
        const avatar = button('账号菜单，person' + width)
        const avatars = page.locator('.dock-avatar')
        await expect(avatar.locator('.dock-avatar')).toBeVisible()
        const openSettings = async () => {
          await expect(page.getByTitle(/工作区设置/)).toHaveCount(1)
          await expect(avatar).toBeInViewport({ ratio: 1 })
          await avatar.click()
          await expect(avatars).toHaveCount(1)
          const settings = page.getByRole('dialog', { name: '工作区设置' })
          await expect(settings.getByLabel('导入策略', { exact: true })).toBeVisible()
          await expect(settings.getByRole('button', { name: '退出登录' })).toBeVisible()
        }
        if (width === 969) {
          for (const toggle of ['收起左侧菜单', '展开左侧菜单']) {
            await expect(page.locator('.sidebar').getByRole('button', { name: /工作区设置/ })).toHaveCount(0)
            await openSettings()
            await page.keyboard.press('Escape')
            await expect(avatar).toHaveAttribute('aria-expanded', 'false')
            await button(toggle).click()
          }
        }
        for (const layout of ['切换为顶部横向导航', '切换为左侧纵向导航']) {
          await expect(avatar).toBeInViewport({ ratio: 1 })
          await button('打开工具箱').click()
          await page.locator('.toolbox').getByRole('button', { name: '收起工具箱' }).click()
          await openSettings()
          await button('退出登录').click()
          await button('取消').click()
          await button(layout).click()
        }
        await avatar.click()
        await button('退出登录').click()
        await button(global ? '退出 Office 和 Studio' : '仅退出 Office').click()
        await expect(page.getByRole('heading', { name: '登录到 Docs' })).toBeVisible()
        await page.reload()
        await expect(button('登录')).toBeVisible()
        await expect(page.getByLabel('密码', { exact: true })).toBeInViewport({ ratio: 1 })
        await expect(button('登录')).toBeInViewport({ ratio: 1 })
        if (width === 390) await expect(page.locator('.docs-login__art')).toBeHidden()
        await expect(button('使用当前 Studio 账号继续')).toHaveCount(0)
        assert.equal(accounts.has(account), !global)
        assert.equal((await send(list, { headers: session })).status, 401)
        await page.close()
      })
    }
  }
})
