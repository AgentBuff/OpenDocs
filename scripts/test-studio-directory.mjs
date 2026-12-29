// Optional contract test. No live URL, Studio data directory or real account as input.
import assert from 'node:assert/strict'
import { execFile, spawn } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { once } from 'node:events'
import { mkdtemp, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { createServer } from 'node:http'
import { tmpdir } from 'node:os'
import { createRequire } from 'node:module'
import { join, resolve } from 'node:path'
import { test } from 'node:test'
import { setTimeout as sleep } from 'node:timers/promises'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { promisify } from 'node:util'
import { officeGateway } from '../web/scripts/office-oauth.mjs'

if (
  (process.env.OO_TEST_SYSTEM_IME === '1' || process.env.OO_TEST_SYSTEM_CLIPBOARD === '1') &&
  process.env.OO_TEST_BROWSER !== '1'
) {
  throw new Error('系统输入法和剪贴板验收需要 OO_TEST_BROWSER=1')
}
const studioDir = process.env.AGENTBUFF_STUDIO_DIR || '../agentbuff-studio'
const { studioOAuth } = await import(pathToFileURL(join(studioDir, 'web-react/server/oauth.mjs')))
const send = (url, init) => fetch(url, { ...init, redirect: 'manual', signal: AbortSignal.timeout(10000) })
const secret = () => randomBytes(24).toString('hex')

async function bind(server, port = 0) {
  server.listen(port, '127.0.0.1')
  await once(server, 'listening')
  return server.address().port
}
async function freePort() {
  const server = createServer()
  const port = await bind(server)
  await new Promise((resolve) => server.close(resolve))
  return port
}

test('fresh Studio H2 → OAuth2 → Docs follows moves, disable, recovery and tenant isolation', async (t) => {
  const work = await mkdtemp(join(tmpdir(), 'docs-studio-h2-'))
  const env = { PATH: process.env.PATH, HOME: work, LANG: 'en_US.UTF-8' }
  const children = [],
    listeners = []
  const launch = (bin, args, options = {}) => {
    const child = spawn(bin, args, {
      env: { ...env, ...options },
      cwd: work,
      stdio: ['ignore', 'pipe', 'ignore'],
    })
    children.push(child)
    return child
  }
  t.after(async () => {
    for (const listener of listeners) {
      listener.close()
      listener.closeAllConnections()
    }
    for (const child of children.reverse()) {
      if (child.exitCode !== null || child.signalCode || !child.pid) continue
      const stopped = once(child, 'exit')
      child.kill()
      const timer = setTimeout(() => child.kill('SIGKILL'), 12000)
      await stopped
      clearTimeout(timer)
    }
    await rm(work, { recursive: true, force: true })
  })
  // Use the H2 seed only on the random port announced by this JVM.
  const jar = resolve(
    process.env.STUDIO_TEST_JAR || join(studioDir, 'studio-app/target/studio-app-1.0-SNAPSHOT.jar'),
  )
  const jvm = launch('java', [
    '-Xmx512m',
    '-Duser.home=' + work,
    '-jar',
    jar,
    '--spring.profiles.active=h2',
    '--server.address=127.0.0.1',
    '--server.port=0',
    '--spring.h2.console.enabled=false',
    '--studio.office.url=http://127.0.0.1:1',
  ])
  let api,
    tail = ''
  jvm.stdout.on('data', (buf) => {
    tail = (tail + buf.toString()).slice(-4096)
    const port = tail.match(/Tomcat started on port (\d+)/)?.[1]
    if (port) api = 'http://127.0.0.1:' + port
  })
  for (let i = 0; !api && i < 450 && jvm.exitCode === null; i++) await sleep(200)
  assert.ok(api, 'Studio requires a built JAR and JDK 21')
  let admin
  const call = async (method, path, body) => {
    assert.equal(jvm.exitCode, null)
    const res = await send(api + '/api/' + path, {
      method,
      headers: {
        'content-type': 'application/json',
        ...(admin && path !== 'auth/login' ? { satoken: admin } : {}),
      },
      body: body && JSON.stringify(body),
    })
    assert.equal(res.status, 200, path)
    const envelope = await res.json()
    assert.equal(envelope.code, 0, path)
    return envelope.data
  }
  for (let i = 0; !admin && i < 30; i++) {
    try {
      admin = (await call('POST', 'auth/login', { username: 'admin', password: 'admin123' })).token
    } catch {
      await sleep(500)
    }
  }
  assert.ok(admin, 'Fresh H2 fixture did not initialize')
  const key = join(work, 'session'),
    output = join(work, 'members.json')
  await writeFile(key, admin, { mode: 0o600 })
  const org = async (orgName, parentId = 0) =>
    (await call('POST', 'system/orgs', { orgName, parentId, orgType: parentId ? 2 : 1 })).id
  const root = await org('文档验收'),
    dept = await org('研发', root),
    sub = await org('前端', dept)
  const moved = await org('设计', root),
    outside = await org('外部组织')
  const tenantInfo = { tenantCode: 'docsqa', companyName: '租户验收' }
  const tenant = await call('POST', 'system/tenants', { ...tenantInfo, status: 1 })
  const password = secret()
  for (const [username, orgId] of [
    ['writer', sub],
    ['owner', root],
    ['peer', sub],
    ['outsider', outside],
    ['tenantwriter', tenant.orgId],
  ]) {
    await call('POST', 'system/users', {
      username,
      password,
      nickname: username,
      orgId,
      status: 1,
      roleIds: [],
    })
  }
  const syncArgs = [
    fileURLToPath(new URL('./sync-studio-directory.py', import.meta.url)),
    '--origin',
    api,
    '--root',
    String(root),
    '--root',
    String(tenant.orgId),
    '--token-file',
    key,
    '--output',
    output,
  ]
  const sync = async () => {
    await promisify(execFile)('python3', [...syncArgs, '--renew-unchanged'], { env, timeout: 15000 })
    return JSON.parse(await readFile(output, 'utf8'))
  }
  const rows = await sync()
  assert.deepEqual(
    rows
      .filter((r) => r.organizationName === '文档验收')
      .map((r) => r.displayName)
      .sort(),
    ['owner', 'peer', 'writer'],
  )
  assert.equal(
    rows.some((r) => r.displayName === 'outsider'),
    false,
  )
  assert.equal(
    rows.find((r) => r.displayName === 'tenantwriter').organizationId,
    'studio-org-' + tenant.id + '-' + tenant.orgId,
  )
  const writer = rows.find((r) => r.displayName === 'writer')
  assert.deepEqual(writer.ancestors, [{ id: 'studio-dept-' + dept, name: '研发' }])
  const uid = writer.userId.slice('studio-'.length)
  const update = (orgId, status = 1) => call('PUT', 'system/users/' + uid, { orgId, status, nickname: 'writer' })

  const issuer = createServer()
  listeners.push(issuer)
  const studio = 'http://127.0.0.1:' + (await bind(issuer))
  const port = await freePort(),
    office = 'http://127.0.0.1:' + port
  const oauth = studioOAuth({ office, studio, api })
  issuer.on('request', (req, res) => oauth(req, res, () => res.writeHead(404).end()))
  const login = async (username) => {
    const { token } = await call('POST', 'auth/login', { username, password })
    const start = await send(office + '/')
    assert.equal(start.status, 303)
    const grant = await send(studio + '/api/oauth2/authorize', {
      method: 'POST',
      headers: { origin: studio, satoken: token },
      body: new URL(start.headers.get('location')).searchParams,
    })
    assert.equal(grant.status, 200)
    const { redirect } = await grant.json()
    assert.equal(new URL(redirect).origin, office)
    const callback = await send(redirect, {
      headers: { cookie: start.headers.get('set-cookie').split(';')[0] },
    })
    assert.equal(callback.status, 303)
    const cookie = callback.headers.getSetCookie().at(-1).split(';')[0]
    const html = await (await send(office, { headers: { cookie } })).text()
    const info = JSON.parse(decodeURIComponent(html.match(/name="office-session" content="([^"]+)"/)[1]))
    assert.equal(info.name, username)
    return { cookie, 'x-office-context': info.context, origin: office, 'content-type': 'application/json' }
  }
  if (process.env.OO_TEST_OFFICE_PACKAGE) {
    const { packageDrill } = await import('./studio-package-drill.mjs')
    await t.test('standalone Office launchers preserve signed-in editing across upgrade, restart and rollback', () =>
      packageDrill({ work, studio, office, output, launch, login, send, freePort, sync }))
    await sync()
  }
  const bindAddress = '127.0.0.1:' + (await freePort())
  const backend = 'http://' + bindAddress,
    serviceKey = secret()
  const rust = launch(resolve(process.env.OO_SERVER_BIN || 'target/debug/oo-server'), [], {
    OO_BIND: bindAddress,
    OO_DATA_DIR: join(work, 'docs'),
    OO_STUDIO_SECRET: serviceKey,
    OO_DIRECTORY_FILE: output,
    OO_DIRECTORY_MEMBERS_ONLY: '1',
    OO_DIRECTORY_REFRESH_SECONDS: '1',
    OO_DIRECTORY_MAX_AGE_SECONDS: '10',
  })
  rust.stdout.resume()
  for (let i = 0; i < 100; i++) {
    if (
      await send(backend + '/api/health')
        .then((r) => r.ok)
        .catch(() => false)
    )
      break
    await sleep(100)
  }
  assert.equal(rust.exitCode, null)
  // Keep all clipboard tests synthetic. No local pasteboard access in H2.
  let pasteReads = 0
  const gateway = officeGateway({
    office,
    studio,
    backend,
    secret: serviceKey,
    dist: process.env.OFFICE_DIST,
    readWps: async () => {
      pasteReads++
      return Buffer.from('<p>合成图片内容</p>')
    },
  })
  listeners.push(gateway)
  await bind(gateway, port)
  const list = office + '/api/artifacts'
  const owner = await login('owner'),
    session = await login('writer')
  assert.equal((await send(list, { headers: await login('outsider') })).status, 403)
  const doc = await send(list, {
    method: 'POST',
    headers: owner,
    body: JSON.stringify({ kind: 'document', title: '目录验收' }),
  })
  assert.ok(doc.ok)
  const path = list + '/' + (await doc.json()).id
  const paste = async (headers, status) => {
    const count = pasteReads
    const response = await send(office + '/api/local/wps-paste', {
      method: 'POST',
      headers: {
        ...headers, 'sec-fetch-site': 'same-origin',
        'x-office-paste-document': path.slice(list.length + 1),
        'x-office-paste-sha256': 'a'.repeat(64),
      },
    })
    assert.equal(response.status, status)
    const result = await response.text()
    assert.equal(result.includes('合成图片内容'), status === 200)
    if (status === 503) assert.equal(JSON.parse(result).code, 'directory_expired')
    assert.equal(pasteReads, count + (status === 200 ? 1 : 0))
  }
  const grantDepartment = async (url) => send(url + '/organization', {
    method: 'PUT',
    headers: owner,
    body: JSON.stringify({
      organizationId: writer.organizationId,
      departmentId: writer.ancestors[0].id,
      expectedRole: 'none',
      role: 'editor',
    }),
  })
  assert.ok((await grantDepartment(path)).ok)
  // Use real nonempty protected resources so a missing fixture cannot look
  // like successful revocation. All accounts live in this test's H2 instance.
  const form = new FormData()
  const bytes = await readFile(new URL('../fixtures/import-export/nested-cell-pictures.docx', import.meta.url))
  form.append('file', new Blob([bytes]), '部门图文.docx')
  const uploadHeaders = new Headers(owner)
  uploadHeaders.delete('content-type')
  const imported = await send(list + '/import', { method: 'POST', headers: uploadHeaders, body: form })
  assert.equal(imported.status, 201)
  const media = list + '/' + (await imported.json()).id
  assert.ok((await grantDepartment(media)).ok)
  const { assets } = await (await send(media + '/assets', { headers: owner })).json()
  assert.equal(assets.length, 1)
  const picture = media + '/assets/' + assets[0].assetId
  const create = async (headers, title) => {
    const response = await send(list, {
      method: 'POST', headers, body: JSON.stringify({ kind: 'document', title }),
    })
    assert.equal(response.status, 201)
    return list + '/' + (await response.json()).id
  }
  const direct = await create(owner, '独立直授')
  const personal = await create(session, '成员自有')
  assert.ok((await grantDepartment(direct)).ok)
  assert.ok((await send(direct + '/collaborators/' + writer.userId, {
    method: 'PUT', headers: owner, body: JSON.stringify({ role: 'editor' }),
  })).ok)
  const resources = [
    path + '/access', path + '/snapshot', path + '/history', path + '/reviews', path + '/events?sinceRevision=1',
    path + '/revisions', path + '/revisions/1',
    media + '/source', media + '/assets', picture, media + '/export/docx',
  ]
  const probe = async (headers, status) => {
    // Raw metadata is owner-only even for an authorized department editor.
    assert.equal((await send(path, { headers })).status, status === 200 ? 403 : status)
    for (const url of resources) {
      const res = await send(url, { headers })
      assert.equal(res.status, status, url.slice(list.length))
      const body = Buffer.from(await res.arrayBuffer())
      if (status === 200) {
        if (url.endsWith('/source')) assert.deepEqual(body, bytes)
        if (url === picture) assert.equal(body.subarray(1, 4).toString(), 'PNG')
        if (url.endsWith('/reviews')) assert.ok(body.includes('部门验收批注'))
        if (url.endsWith('/revisions/1')) assert.equal(JSON.parse(body).artifact.revision, 1)
        if (url.endsWith('/revisions')) assert.ok(JSON.parse(body).length >= 2)
        if (url.endsWith('/docx')) assert.equal(body.subarray(0, 2).toString(), 'PK')
      } else {
        assert.notEqual(body.subarray(0, 2).toString(), 'PK')
        assert.notEqual(body.subarray(1, 4).toString(), 'PNG')
        assert.ok(!body.includes('部门验收批注') && !body.includes('调岗测试') && !body.includes('相邻外格'))
      }
    }
    if (status === 403) {
      const page = await send(list, { headers })
      assert.equal(page.status, 200)
      const { artifacts } = await page.json()
      for (const url of [path, media]) assert.ok(!artifacts.some((row) => list + '/' + row.id === url))
    }
    if (status !== 200) {
      assert.equal((await send(path + '/event-stream', { headers })).status, status)
    }
  }
  const independent = async (headers, status) => {
    for (const url of [direct, personal]) {
      assert.equal((await send(url + '/snapshot', { headers })).status, status)
    }
  }
  const check = async (headers, status, tries = 35) => {
    for (let i = 0; i < tries; i++) {
      const res = await send(path + '/access', { headers })
      if (res.status === status) {
        if (status === 200) assert.equal((await res.json()).role, 'editor')
        if (status === 503) assert.equal((await res.json()).code, 'directory_expired')
        return
      }
      if (i === tries - 1) assert.equal(res.status, status)
      await sleep(150)
    }
  }
  const snapshot = async () => (await (await send(path + '/snapshot', { headers: owner })).json()).artifact
  const edit = async (headers, status, actorId = writer.userId) => {
    const before = await snapshot()
    const block = before.payload.data.blocks.find((b) => b.kind.type === 'paragraph')
    const id = crypto.randomUUID()
    const text = '调岗测试 ' + id
    const res = await send(path + '/transactions', {
      method: 'POST',
      headers: { ...headers, 'if-match': '"' + before.revision + '"', 'x-transaction-id': id },
      body: JSON.stringify({
        artifactId: before.artifactId,
        baseRevision: before.revision,
        protocolVersion: 1,
        transactionId: id,
        intentId: id,
        actorId,
        origin: 'local',
        commands: [
          {
            commandId: crypto.randomUUID(),
            typeId: 'document.replaceBlockText',
            payload: { type: 'replaceBlockText', blockId: block.id, content: { text, runs: [] } },
          },
        ],
      }),
    })
    assert.equal(res.status, status)
    const after = await snapshot()
    if (status === 200) {
      assert.equal(after.revision, before.revision + 1)
      assert.ok(JSON.stringify(after.payload).includes(text))
    } else assert.deepEqual(after, before)
  }
  await check(session, 200)
  await edit(session, 200)
  const edited = await snapshot()
  const blockId = edited.payload.data.blocks.find((b) => b.content?.text?.startsWith('调岗测试')).id
  const comment = await send(path + '/reviews', {
    method: 'POST', headers: owner,
    body: JSON.stringify({
      threadId: crypto.randomUUID(), messageId: crypto.randomUUID(), body: '部门验收批注',
      anchor: { version: 2, revision: edited.revision, ranges: [{ blockId, start: 0, end: 2 }] },
    }),
  })
  assert.equal(comment.status, 201)
  await probe(session, 200)
  await paste(session, 200)
  await paste({ ...owner, cookie: session.cookie }, 401)
  const external = await login('tenantwriter')
  assert.equal((await send(list, { headers: external })).status, 200)
  await check(external, 403)
  await paste(external, 403)
  await probe(external, 403)
  await independent(external, 403)
  await edit(external, 403, rows.find((r) => r.displayName === 'tenantwriter').userId)
  await call('PUT', 'system/tenants/' + tenant.id, { ...tenantInfo, status: 0 })
  assert.equal((await sync()).length, 3)
  for (let i = 0; i < 35; i++) {
    const res = await send(list, { headers: external })
    if (res.status === 403 || res.status === 401) break
    if (i === 34) assert.fail('disabled tenant still active')
    await sleep(150)
  }
  const stream = await send(path + '/event-stream', { headers: session })
  assert.equal(stream.status, 200)
  const reader = stream.body.getReader()
  assert.equal((await reader.read()).done, false)
  const changedAt = performance.now()
  const observeClose = async () => {
    let payload = ''
    for (;;) {
      const { value, done } = await reader.read()
      if (done) return { elapsed: performance.now() - changedAt, payload }
      payload += Buffer.from(value).toString('utf8')
    }
  }
  const moveAndEdit = async () => {
    await update(moved)
    await sync()
    await check(session, 403)
    const denial = performance.now() - changedAt
    await edit(owner, 200, rows.find((r) => r.displayName === 'owner').userId)
    return denial
  }
  const [{ elapsed, payload }, denial] = await Promise.all([observeClose(), moveAndEdit()])
  assert.doesNotMatch(payload, /event:\s*revision/)
  t.diagnostic(`H2 move → denied in ${Math.round(denial)} ms, stream closed by ${Math.round(elapsed)} ms`)
  await probe(session, 403)
  await independent(session, 200)
  await edit(session, 403)
  assert.equal((await send(list, { headers: session })).status, 200)
  await update(sub)
  await sync()
  await check(session, 200)
  await update(sub, 0)
  assert.equal((await sync()).length, 2)
  await check(session, 401)
  await paste(session, 401)
  const disabledLogin = await send(api + '/api/auth/login', {
    method: 'POST', headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ username: 'writer', password }),
  })
  const disabled = await disabledLogin.json()
  assert.ok([200, 401, 403].includes(disabledLogin.status) && disabled.code !== 0 && !disabled.data?.token)
  await probe(session, 401)
  await independent(session, 401)
  await update(sub)
  await sync()
  let fresh = await login('writer')
  await check(fresh, 200)
  await probe(fresh, 200)
  await independent(fresh, 200)
  await edit(fresh, 200)
  await check(session, 401)
  await probe(session, 401)
  await independent(session, 401)
  await edit(session, 401)

  const watcher = launch('python3', [...syncArgs, '--interval-seconds', '1', '--timeout-seconds', '6'])
  watcher.stdout.resume()
  // A fresh subscription starts at the current revision. The normal API
  // timeout (10s) would otherwise race the deliberately expired 10s roster.
  const subscription = async (headers, revision) => {
    const response = await fetch(path + '/event-stream?sinceRevision=' + revision, {
      headers, redirect: 'error', signal: AbortSignal.timeout(35000),
    })
    assert.equal(response.status, 200)
    const reader = response.body.getReader()
    assert.equal((await reader.read()).done, false)
    return async () => {
      let payload = ''
      for (;;) {
        const { value, done } = await reader.read()
        if (done) break
        payload += Buffer.from(value).toString('utf8')
      }
      assert.doesNotMatch(payload, /event:\s*revision|调岗测试/)
      return performance.now()
    }
  }
  await t.test('scheduled publications renew unchanged membership and follow department moves', async () => {
    const current = await snapshot()
    const membership = await readFile(output)
    for (let renewal = 0; renewal < 2; renewal++) {
      const modified = (await stat(output)).mtimeMs
      for (let i = 0; i < 40 && (await stat(output)).mtimeMs === modified; i++) await sleep(100)
      assert.ok((await stat(output)).mtimeMs > modified)
      assert.deepEqual(await readFile(output), membership)
      await check(fresh, 200)
      assert.deepEqual(await snapshot(), current)
    }
    const closed = await subscription(fresh, current.revision)
    const start = performance.now()
    const [ended, rejected] = await Promise.all([closed(), (async () => {
      await update(moved)
      // No forced sync. The background watcher and server must both observe it.
      await check(fresh, 403, 90)
      return performance.now()
    })()])
    t.diagnostic(`Scheduled move → denied in ${Math.round(rejected - start)} ms, stream closed by ${Math.round(ended - start)} ms`)
    await probe(fresh, 403)
    await paste(fresh, 403)
    await independent(fresh, 200)
    await edit(fresh, 403)
    await update(sub)
    await check(fresh, 200)
    await paste(fresh, 200)
    assert.deepEqual(await snapshot(), current)
  })

  if (process.env.OO_TEST_BROWSER === '1') {
    await t.test('changing accounts and disabling a user hide open documents and workspace results', async () => {
      const { chromium, expect } = createRequire(new URL('../web/package.json', import.meta.url))(
        '@playwright/test',
      )
      const browser = await chromium.launch()
      const before = await snapshot()
      const url = office + '/?doc=' + before.artifactId
      const addLogin = async (context, headers) => {
        const [name, value] = headers.cookie.split('=')
        await context.addCookies([{ name, value, url: office, httpOnly: true }])
      }
      const opened = async (context, target) => {
        const page = await context.newPage()
        await page.goto(target)
        await expect(page.getByText(/调岗测试 /).first()).toBeVisible({ timeout: 20000 })
        return page
      }
      const hidden = async (page) => {
        await expect(page.locator('.block-row__content')).toHaveCount(0, { timeout: 26000 })
        await expect(page.locator('body')).not.toContainText('调岗测试')
        await expect(page.locator('body')).not.toContainText('目录验收')
        await expect(page).not.toHaveTitle(/目录验收/)
      }
      try {
        const switched = await browser.newContext()
        await addLogin(switched, fresh)
        const old = await opened(switched, url)
        await addLogin(switched, owner)
        const newHome = await switched.newPage()
        await newHome.goto(office)
        const ownerFile = newHome.getByText('独立直授', { exact: true }).first()
        await expect(ownerFile).toBeVisible({ timeout: 15000 })
        // Even an owner cookie must not change the identity of the previous tab.
        const status = await old.evaluate(async endpoint =>
          (await fetch(endpoint, { method: 'POST', body: '{}' })).status, path + '/transactions')
        assert.equal(status, 401)
        await old.evaluate(() => window.dispatchEvent(new Event('focus')))
        await hidden(old)
        await expect(ownerFile).toBeVisible()
        await expect(newHome.getByText(/登录已失效/)).toHaveCount(0)
        await switched.close()

        const writerContext = await browser.newContext()
        await addLogin(writerContext, fresh)
        const editor = await opened(writerContext, url)
        const shared = await opened(writerContext, url + '&shared=1')
        const home = await writerContext.newPage()
        await home.goto(office)
        await expect(home.getByText('成员自有', { exact: true }).first()).toBeVisible({ timeout: 15000 })
        // This tab cannot learn about expiry from its own inbox poll.
        await home.route('**/api/**', route => route.abort())
        const closed = await subscription(fresh, before.revision)
        const start = performance.now()
        await update(sub, 0)
        // Do not trigger focus, reload, a manual publication or an API check
        // in these pages. The subscription and workspace poll must suffice.
        const [end] = await Promise.all([
          closed(), hidden(editor), hidden(shared),
          expect(home.getByRole('alert')).toContainText(/登录已失效/, { timeout: 20000 }),
        ])
        t.diagnostic(`Disabled user → stream closed by ${Math.round(end - start)} ms, pages cleared by ${Math.round(performance.now() - start)} ms`)
        await expect(home.locator('body')).not.toContainText('成员自有')
        await check(fresh, 401)
        await paste(fresh, 401)
        await independent(fresh, 401)
        await update(sub)
        const restored = await login('writer')
        await check(restored, 200, 90)
        await independent(restored, 200)
        await check(fresh, 401)
        await hidden(editor)
        await hidden(shared)
        assert.deepEqual(await snapshot(), before)
        fresh = restored
      } finally {
        await browser.close()
      }
    })
    await t.test('three Studio H2 accounts review Chinese text with inherited department access', async () => {
      const { chromium, expect } = createRequire(new URL('../web/package.json', import.meta.url))(
        '@playwright/test',
      )
      const { verifyStudioReview } = await import('../web/scripts/test-studio-review.mjs')
      const second = await login('peer')
      await check(second, 200)
      const created = await send(list, {
        method: 'POST',
        headers: owner,
        body: JSON.stringify({ kind: 'document', title: '组织修订验收' }),
      })
      assert.equal(created.status, 201)
      const { id } = await created.json()
      const target = list + '/' + id
      const role = await send(target + '/organization', {
        method: 'PUT',
        headers: owner,
        body: JSON.stringify({
          organizationId: writer.organizationId,
          departmentId: writer.ancestors[0].id,
          expectedRole: 'none',
          role: 'editor',
        }),
      })
      assert.ok(role.ok)
      const verify = (browser, desktop) =>
        verifyStudioReview({
          browser,
          desktop,
          expect,
          office,
          owner,
          editor: fresh,
          peer: second,
          editorId: writer.userId,
          peerId: rows.find((r) => r.displayName === 'peer').userId,
          url: office + '/?doc=' + id,
          read: async (suffix) => {
            const response = await send(target + suffix, { headers: owner })
            assert.equal(response.status, 200)
            return response.json()
          },
        })
      if (process.env.OO_TEST_SYSTEM_IME === '1') {
        const { withDesktop } = await import('./ime/desktop.mjs')
        return withDesktop(chromium, office, verify)
      }
      const browser = await chromium.launch()
      try {
        await verify(browser)
      } finally {
        await browser.close()
      }
    })
  }

  if (process.env.OO_TEST_SYSTEM_CLIPBOARD === '1') {
    await t.test('Studio H2 browser pastes Office pictures from the X11 clipboard', async () => {
      const { chromium, expect } = createRequire(new URL('../web/package.json', import.meta.url))(
        '@playwright/test',
      )
      const { withDesktop } = await import('./ime/desktop.mjs')
      const { verifySystemClipboard } = await import('./ime/clipboard.mjs')
      const created = await send(list, {
        method: 'POST',
        headers: owner,
        body: JSON.stringify({ kind: 'document', title: '系统剪贴板验收' }),
      })
      assert.equal(created.status, 201)
      const { id } = await created.json()
      await withDesktop(chromium, office, (browser, desktop) =>
        verifySystemClipboard({
          browser,
          desktop,
          expect,
          office,
          owner,
          id,
          read: async () => {
            const response = await send(list + '/' + id + '/snapshot', { headers: owner })
            assert.equal(response.status, 200)
            return (await response.json()).artifact
          },
        }),
      )
    })
  }

  await t.test(
    'Studio sign-out stops renewal and rotating the token checks the new department before reopening',
    async () => {
      const before = await snapshot()
      let browser, docPage, home, expect
      if (process.env.OO_TEST_BROWSER === '1') {
        const pw = createRequire(new URL('../web/package.json', import.meta.url))('@playwright/test')
        expect = pw.expect
        browser = await pw.chromium.launch()
      }
      try {
        if (browser) {
          const context = await browser.newContext()
          const [name, value] = fresh.cookie.split('=')
          await context.addCookies([{ name, value, url: office, httpOnly: true }])
          docPage = await context.newPage()
          await docPage.goto(office + '/?doc=' + before.artifactId)
          await expect(docPage.getByText(/调岗测试 /).first()).toBeVisible({ timeout: 15000 })
          const ownerContext = await browser.newContext()
          const [homeName, homeValue] = owner.cookie.split('=')
          await ownerContext.addCookies([{ name: homeName, value: homeValue, url: office, httpOnly: true }])
          home = await ownerContext.newPage()
          home.on('response', response => {
            if (new URL(response.url()).pathname === '/api/artifacts/notifications')
              t.diagnostic('Workspace notifications HTTP ' + response.status())
          })
          await home.goto(office)
          await expect(home.getByText('目录验收', { exact: true }).first()).toBeVisible()
        }
        const closed = await subscription(fresh, before.revision)
        const start = performance.now()
        const [ended] = await Promise.all([closed(), (async () => {
          await call('POST', 'auth/logout')
          await check(fresh, 503, 110)
        })()])
        t.diagnostic(`Sync token logout → stream closed by ${Math.round(ended - start)} ms`)
        await probe(fresh, 503)
        await independent(fresh, 503)
        await paste(fresh, 503)
        await paste(owner, 503)
        assert.equal(watcher.exitCode, null)
        const last = (await stat(output)).mtimeMs
        const lock = (page) => page.getByRole('dialog', { name: '组织目录已过期' })
        const retry = (page) => lock(page).getByRole('button', { name: '重新核对' })
        if (browser) {
          await home.bringToFront()
          assert.equal(await home.evaluate(() => document.hidden), false)
          await home.evaluate(() => window.dispatchEvent(new Event('focus')))
          await expect(lock(home)).toBeVisible()
          await expect(home.getByText('目录验收', { exact: true })).toHaveCount(0)
          await expect(lock(docPage)).toBeVisible({ timeout: 17000 })
          await expect(docPage.locator('.block-row__content').first()).toBeHidden()
        }
        const replacement = (await call('POST', 'auth/login', { username: 'admin', password: 'admin123' })).token
        assert.ok(replacement && replacement !== admin)
        admin = replacement
        await update(moved)
        assert.equal((await stat(output)).mtimeMs, last)
        await writeFile(key + '.next', admin, { mode: 0o600 })
        await rename(key + '.next', key)
        await check(fresh, 403)
        await paste(fresh, 403)
        await paste(owner, 200)
        if (browser) {
          await docPage.evaluate(() => window.dispatchEvent(new Event('focus')))
          await expect(docPage.locator('.viewer-error')).toBeVisible()
          await expect(docPage.locator('.block-row__content')).toHaveCount(0)
          await retry(home).click()
          await expect(home.getByRole('button', { name: /账号菜单/ })).toBeVisible()
          await expect(home.getByText('目录验收', { exact: true }).first()).toBeVisible()
        }
        await update(sub)
        await check(fresh, 200)
        if (browser) {
          await docPage.evaluate(() => window.dispatchEvent(new Event('focus')))
          await expect(docPage.getByText(/调岗测试 /).first()).toBeVisible()
        }
        assert.deepEqual(await snapshot(), before)
      } finally {
        await browser?.close()
      }
    },
  )
})
