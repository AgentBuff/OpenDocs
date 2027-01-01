// Offline recovery drill. Never read or replace a running workspace.
import assert from 'node:assert/strict'
import { generateKeyPairSync, sign } from 'node:crypto'
import { createTestIssuer } from '../web/scripts/sheet-test-issuer.mjs'
import { test } from 'node:test'
import { spawn, execFile, execFileSync } from 'node:child_process'
import { once } from 'node:events'
import { promisify } from 'node:util'
import { createServer as createHttpServer } from 'node:http'
import { cp, stat, mkdir, mkdtemp, readFile, readdir, rename, rm, symlink, utimes, writeFile } from 'node:fs/promises'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { setTimeout as sleep } from 'node:timers/promises'
import { fileURLToPath } from 'node:url'

const bin = name => resolve(process.env.CARGO_TARGET_DIR || 'target', 'debug', name)
const apiPrefix = '/api/artifacts'
const cleanEnv = { PATH: process.env.PATH }
const previousServer = process.env.OO_PREVIOUS_SERVER || bin('oo-server')
// Test-only Core identity. A fresh key and loopback port belong to one drill.
// No authentication bypass or identity header is enabled in the Office binary.
async function startTestCore() {
  const { publicKey, privateKey } = generateKeyPairSync('rsa', { modulusLength: 2048 })
  const kid = 'restore-drill'
  const issuer = createTestIssuer({ ...publicKey.export({ format: 'jwk' }), kid, use: 'sig', alg: 'RS256' },
    ['alice', 'bob', 'carol'])
  issuer.listen(0, '127.0.0.1')
  await once(issuer, 'listening')
  const url = 'http://127.0.0.1:' + issuer.address().port
  const encode = value => Buffer.from(JSON.stringify(value)).toString('base64url')
  const authorization = (sub = 'dev-user') => {
    const claims = { iss: url, sub, tid: 'restore-test', ttype: 'enterprise', apps: ['office'],
      roles: [], exp: Math.floor(Date.now() / 1000) + 300 }
    const input = encode({ alg: 'RS256', kid, typ: 'JWT' }) + '.' + encode(claims)
    return 'Bearer ' + input + '.' + sign('RSA-SHA256', Buffer.from(input), privateKey).toString('base64url')
  }
  return { url, authorization, close: () => issuer.close() }
}

async function withServer(directory, run, executable = bin('oo-server'), options = {}) {
  const probe = createServer()
  probe.listen(0, '127.0.0.1')
  await once(probe, 'listening')
  const bind = '127.0.0.1:' + probe.address().port
  await new Promise(resolve => probe.close(resolve))
  const core = options.OO_STUDIO_SECRET ? null : await startTestCore()
  if (core) options = { ...options, CORE_ISSUER: core.url }
  const server = spawn(executable, [], {
    env: { ...cleanEnv, ...options, OO_BIND: bind, OO_DATA_DIR: directory }, stdio: ['ignore', 'ignore', 'inherit'],
  })
  const stopped = once(server, 'exit')
  const origin = 'http://' + bind
  const request = async (path, init) => {
    const headers = new Headers(init?.headers)
    if (core && path !== '/api/health' && !headers.has('authorization')) headers.set('authorization', core.authorization())
    const res = await fetch(origin + path, { ...init, headers, signal: AbortSignal.timeout(10000) })
    if (!res.ok) throw new Error(path + ' HTTP ' + res.status + ' ' + (await res.text()).slice(0, 180))
    return res
  }
  try {
    await once(server, 'spawn')
    for (let attempt = 0; attempt < 100; attempt++) {
      if (server.exitCode !== null || server.signalCode) throw new Error('Temporary server stopped')
      if (await request('/api/health').then(res => res.ok).catch(() => false)) {
        return await run(request, origin, core?.authorization)
      }
      await sleep(100)
    }
    throw new Error('Temporary server did not start')
  } finally {
    core?.close()
    server.kill('SIGTERM')
    await stopped
  }
}

test('cold backup, migrate a copy, recover source, revision, asset, history and DOCX export', async t => {
  const temp = await mkdtemp(join(tmpdir(), 'docs-restore-'))
  t.after(() => rm(temp, { recursive: true, force: true }))
  const original = join(temp, 'original')
  const backup = join(temp, 'backup')
  const upgrade = join(temp, 'upgrade')
  const rollback = join(temp, 'rollback')
  const source = await readFile(new URL('../fixtures/sample.docx', import.meta.url))
  const upload = async (request, path, bytes = source) => {
    const data = new FormData()
    data.append('file', new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), 'sample.docx')
    return (await request(path, { method: 'POST', body: data })).json()
  }
  const { id, root, assetId, initial, saved, history, text, edit, transactionId } = await withServer(original, async request => {
    const { id } = await upload(request, apiPrefix + '/import')
    const root = apiPrefix + '/' + id
    const { assetId } = await upload(request, root + '/assets')
    const initial = (await (await request(root + '/snapshot')).json()).artifact
    const block = initial.payload.data.blocks.find(block => block.kind.type === 'paragraph')
    const transactionId = crypto.randomUUID()
    const text = '恢复演练 ' + transactionId
    const edit = {
      method: 'POST',
      headers: { 'content-type': 'application/json', 'if-match': '"' + initial.revision + '"', 'x-transaction-id': transactionId },
      body: JSON.stringify({
        artifactId: id, baseRevision: initial.revision, protocolVersion: 1, transactionId, intentId: transactionId,
        actorId: 'dev-user', origin: 'local', commands: [{
          commandId: crypto.randomUUID(), typeId: 'document.replaceBlockText',
          payload: { type: 'replaceBlockText', blockId: block.id, content: { text, runs: [] } },
        }],
      }),
    }
    await request(root + '/transactions', edit)
    const saved = (await (await request(root + '/snapshot')).json()).artifact
    assert.equal(saved.revision, initial.revision + 1)
    assert.equal(saved.payload.data.blocks.find(item => item.id === block.id).content.text, text)
    const history = await (await request(root + '/history')).json()
    return { id, root, assetId, initial, saved, history, text, edit, transactionId }
  }, previousServer)
  await cp(original, backup, { recursive: true })
  await cp(backup, upgrade, { recursive: true })
  const tool = (name, ...args) => execFileSync(bin(name), [upgrade, ...args], { env: cleanEnv })
  tool('migrate-artifact-schema')
  tool('migrate-artifact-schema', '--apply')
  tool('rebuild-asset-references', '--apply')
  tool('migrate-artifact-schema')
  const schema = await readFile(new URL('../web/packages/schema/src/artifact.ts', import.meta.url), 'utf8')
  const version = Number(/export const CURRENT_SCHEMA_VERSION = (\d+)/.exec(schema)?.[1])
  assert.ok(Number.isSafeInteger(version))
  const check = async (request, origin, authorization, upgraded = false) => {
    // A client that missed the last acknowledgement may reconnect to either version.
    const replay = await (await request(root + '/transactions', edit)).json()
    assert.equal(replay.transactionId, transactionId)
    assert.equal(replay.revision, saved.revision)
    assert.deepEqual(replay.events, [])
    assert.deepEqual(replay.mutations, [])
    const { stdout: fault } = await promisify(execFile)(process.execPath, [fileURLToPath(new URL('./fault-injection.mjs', import.meta.url))], {
      env: { ...cleanEnv, OO_API_URL: origin, OO_ARTIFACT_ID: id, OO_DRILL_AUTHORIZATION: authorization() }, encoding: 'utf8',
    })
    assert.equal(JSON.parse(fault).staleRevision, 409)
    const expected = artifact => upgraded ? { ...artifact, schemaVersion: version } : artifact
    const actual = (await (await request(root + '/snapshot')).json()).artifact
    t.diagnostic('snapshot v' + saved.schemaVersion + ' -> v' + actual.schemaVersion)
    assert.deepEqual(actual, expected(saved))
    assert.deepEqual(await (await request(root + '/history')).json(), history)
    const previous = await (await request(root + '/revisions/' + initial.revision)).json()
    assert.deepEqual(previous.artifact, expected(initial))
    for (const path of ['/source', '/assets/' + assetId]) {
      assert.deepEqual(Buffer.from(await (await request(root + path)).arrayBuffer()), source)
    }
    const docx = Buffer.from(await (await request(root + '/export/docx')).arrayBuffer())
    assert.equal(docx.subarray(0, 2).toString(), 'PK')
    const { id: importedId } = await upload(request, apiPrefix + '/import', docx)
    const reimported = (await (await request(apiPrefix + '/' + importedId + '/snapshot')).json()).artifact
    assert.ok(reimported.payload.data.blocks.some(block => block.content?.text === text),
      'DOCX export must contain the saved edit')
  }
  await withServer(upgrade, (request, origin, authorization) => check(request, origin, authorization, true))
  await cp(backup, rollback, { recursive: true })
  await withServer(rollback, check, previousServer)
})

test('directory refresh updates department grants and preserves independent roles without restart', async t => {
  const temp = await mkdtemp(join(tmpdir(), 'docs-directory-'))
  t.after(() => rm(temp, { recursive: true, force: true }))
  const file = join(temp, 'people.json')
  const entry = (userId, departmentId) => ({
    userId, displayName: userId, organizationId: 'org', organizationName: 'Org',
    departmentId, departmentName: departmentId,
  })
  const stable = [entry('alice', 'hr'), entry('carol', 'design')]
  const replace = async rows => {
    await writeFile(file + '.tmp', JSON.stringify(rows))
    await rename(file + '.tmp', file)
  }
  await replace([...stable, entry('bob', 'design')])
  await withServer(join(temp, 'data'), async (request, origin, authorization) => {
    const send = (path, method, data) => request(path, {
      method, headers: { authorization: authorization('alice'), 'content-type': 'application/json' }, body: JSON.stringify(data),
    })
    const { id } = await (await send(apiPrefix, 'POST', { kind: 'document', title: '调岗测试' })).json()
    const path = apiPrefix + '/' + id
    await send(path + '/organization', 'PUT', {
      organizationId: 'org', departmentId: 'design', expectedRole: 'none', role: 'editor',
    })
    const role = async () => {
      const res = await fetch(origin + path + '/access', { headers: { authorization: authorization('bob') }, signal: AbortSignal.timeout(5000) })
      if (res.status === 403) return 'none'
      assert.equal(res.status, 200)
      return (await res.json()).role
    }
    const waitFor = async expected => {
      for (let attempt = 0; attempt < 50; attempt++) {
        if (await role() === expected) return
        await sleep(150)
      }
      assert.equal(await role(), expected)
    }
    assert.equal(await role(), 'editor')
    await replace([...stable, entry('bob', 'hr'), entry('bob', 'design')])
    await sleep(1500)
    assert.equal(await role(), 'editor')
    await replace([...stable, entry('bob', 'hr')])
    await waitFor('none')
    await send(path + '/collaborators/bob', 'PUT', { role: 'viewer' })
    await replace([...stable, entry('bob', 'design')])
    await waitFor('editor')
    await replace(stable)
    await waitFor('viewer')
    const current = await (await request(path + '/snapshot', { headers: { authorization: authorization('alice') } })).json()
    assert.equal(current.artifact.revision, 1)
  }, bin('oo-server'), { OO_DIRECTORY_FILE: file, OO_DIRECTORY_REFRESH_SECONDS: '1' })
})

test('Studio v36 cutover rejects a live database and damaged snapshot, keeps a usable original', async t => {
  const temp = await mkdtemp(join(tmpdir(), 'studio-cutover-'))
  t.after(() => rm(temp, { recursive: true, force: true }))
  const directory = join(temp, 'docs')
  const tool = fileURLToPath(new URL('./upgrade-studio-docs.py', import.meta.url))
  const run = (...args) => execFileSync('python3', [tool, directory, '--bin-dir', bin(''), '--schema-version', '36', ...args], {
    env: cleanEnv, stdio: 'pipe', encoding: 'utf8', timeout: 60000,
  })
  const probe = createServer()
  probe.listen(0, '127.0.0.1')
  await once(probe, 'listening')
  const port = String(probe.address().port)
  const apply = ['--port', port, '--apply']
  const busy = error => error.stderr?.includes('仍被占用')
  const studio = { OO_STUDIO_SECRET: crypto.randomUUID() }
  const headers = { authorization: 'Bearer ' + studio.OO_STUDIO_SECRET, 'x-studio-user': '11',
    'x-studio-tenant': 'studio-drill', 'content-type': 'application/json' }
  const { id, initial } = await withServer(directory, async request => {
    const { id } = await (await request(apiPrefix, {method:'POST',headers,
      body:JSON.stringify({kind:'document',title:'切换演练'})})).json()
    const initial = await (await request(apiPrefix + '/' + id + '/snapshot', {headers})).json()
    assert.match(run(), /仅演练/)
    assert.throws(() => run(...apply), busy)
    await new Promise(resolve => probe.close(resolve))
    assert.throws(() => run(...apply), busy)
    return { id, initial }
  }, bin('oo-server'), studio).finally(() => { if (probe.listening) probe.close() })
  const file = (await readdir(directory, {recursive:true})).find(key =>
    key.startsWith('blobs/') && key.includes('/artifacts/') && key.endsWith('.json'))
  assert.ok(file)
  const saved = await readFile(join(directory,file))
  const damaged = Buffer.from(saved)
  damaged[0] ^= 1
  await writeFile(join(directory,file), damaged)
  assert.throws(() => run(...apply), error => error.stderr?.includes('校验值不符'))
  assert.deepEqual(await readdir(temp), ['docs'])
  await writeFile(join(directory,file), saved)
  assert.match(run(...apply), /已切换数据目录/)
  // Packaged runtimes check BUILD.txt before opening snapshots. Verify both
  // guards independently, even when the local Cargo bin directory has no manifest.
  const metadata = join(temp, 'metadata')
  await mkdir(metadata)
  const verify33 = () => run('--bin-dir', metadata, '--schema-version', '33', '--verify', '--port', port)
  await writeFile(join(metadata, 'BUILD.txt'), 'snapshot=36\n')
  assert.throws(verify33, error => error.stderr?.includes('制品快照版本与目标版本不符'))
  await writeFile(join(metadata, 'BUILD.txt'), 'snapshot=33\n')
  assert.throws(verify33, error => error.stderr?.includes('非 v33 快照'))
  await writeFile(join(metadata, 'BUILD.txt'), 'snapshot=35\n')
  const verify35 = () => run('--bin-dir', metadata, '--schema-version', '35', '--verify', '--port', port)
  assert.throws(verify35, error => error.stderr?.includes('非 v35 快照'))
  await writeFile(join(metadata, 'BUILD.txt'), 'snapshot=35\nsnapshot=36\n')
  assert.throws(verify35, error => error.stderr?.includes('制品快照版本与目标版本不符'))
  const backup = (await readdir(temp)).find(name => name.startsWith('docs.before-v36-'))
  assert.ok(backup)
  assert.deepEqual(await readFile(join(temp,backup,file)),saved)
  const check = async (request, version) => {
    const snapshot = await (await request(apiPrefix+'/'+id+'/snapshot', {headers})).json()
    assert.deepEqual(snapshot.artifact, {...initial.artifact,schemaVersion:version})
  }
  // Rehearse the launcher in a disposable sibling layout, on the test port.
  // No real Studio configuration, port or secret is used by this test.
  const sandbox = join(temp, 'office')
  const serviceData = join(temp, 'agentbuff-studio/data/office-dev')
  await mkdir(serviceData, {recursive:true})
  await mkdir(join(sandbox, '.dev-data'), {recursive:true})
  await mkdir(join(sandbox, 'scripts'))
  const live = join(serviceData, 'docs')
  await cp(tool, join(sandbox, 'scripts/upgrade-studio-docs.py'))
  await rename(directory, live)
  const candidate = join(sandbox, '.dev-data/docs-v36-p1-01')
  await mkdir(candidate)
  await symlink(bin('oo-server'), join(candidate,'oo-server'))
  await writeFile(join(candidate,'BUILD.txt'), 'snapshot=36\n')
  const launcher = join(sandbox, 'scripts/start.sh')
  const shell = await readFile(new URL('./start-studio-docs-v36.sh', import.meta.url), 'utf8')
  await writeFile(launcher, shell.replace('127.0.0.1:18787', '127.0.0.1:' + port))
  assert.throws(() => execFileSync('sh',[launcher],{env:cleanEnv,stdio:'pipe'}), error => error.stderr?.includes('OO_STUDIO_SECRET'))
  const env = {...cleanEnv, ...studio, OO_STUDIO_V36_DATA_DIR:live}
  const bundle = ['--bundle', 'docs-v36-p1-01']
  assert.throws(() => execFileSync('sh', [launcher, ...bundle], { env:{...cleanEnv,...studio}, stdio:'pipe' }),
    error => error.status===2 && error.stderr.includes('OO_STUDIO_V36_DATA_DIR'))
  for (const invalid of [[],['--bundle','../other'],['--bundle','docs-v33-p1-26/..'],['--bundle'],['--bundle','docs-v33-p1-25'],['--bundle','docs-v35-p1-36']]) {
    assert.throws(() => execFileSync('sh',[launcher,...invalid],{env,stdio:'pipe',timeout:5000}),error=>error.status===2)
  }
  const preflight = () => execFileSync('sh', [launcher, '--bundle', 'docs-v36-p1-01'], {
    env, stdio:'pipe', timeout:5000,
  })
  await writeFile(join(candidate,'BUILD.txt'), 'snapshot=33\n')
  assert.throws(preflight, error => error.stderr?.includes('制品快照版本与目标版本不符'))
  await writeFile(join(candidate,'BUILD.txt'), 'snapshot=36\n')
  const activeFile = join(live, file)
  const good = await readFile(activeFile)
  await rm(activeFile)
  assert.throws(preflight, error => error.stderr?.includes('缺少原件或历史快照'))
  const modified = Buffer.from(good)
  modified[modified.length - 1] ^= 1
  await writeFile(activeFile, modified)
  assert.throws(preflight, error => error.stderr?.includes('校验值不符'))
  assert.deepEqual(await readFile(activeFile), modified)
  await writeFile(activeFile, good)
  {
    const child = spawn('sh',[launcher,'--bundle','docs-v36-p1-01'],{env,stdio:'ignore'})
    const exited = once(child,'exit')
    try {
      await once(child,'spawn')
      const origin = 'http://127.0.0.1:' + port
      for (let i=0;i<100;i++) {
        assert.equal(child.exitCode,null,'Launcher exited early')
        if (await fetch(origin+'/api/health').then(r=>r.ok).catch(()=>false)) break
        await sleep(100)
      }
      assert.equal((await fetch(origin+'/api/artifacts')).status,401)
      const url = origin + apiPrefix + '/' + id + '/snapshot'
      const current = await fetch(url, {headers})
      assert.equal(current.status, 200)
      assert.deepEqual((await current.json()).artifact, initial.artifact)
      const foreign = await fetch(url, {headers: {...headers, 'x-studio-tenant': 'other-drill'}})
      assert.ok([403,404].includes(foreign.status))
    } finally {
      child.kill('SIGTERM')
      await exited
    }
  }
  await withServer(live, request => check(request,36),bin('oo-server'),studio)
  await withServer(join(temp,backup), request => check(request,initial.artifact.schemaVersion),bin('oo-server'),studio)
})

test('Studio directory-only access stops streams and denies owners and direct collaborators after removal', async t => {
  const temp = await mkdtemp(join(tmpdir(), 'docs-members-'))
  t.after(() => rm(temp, {recursive:true, force:true}))
  const file = join(temp,'directory.json')
  const publish = async ids => {
    await writeFile(file+'.next', JSON.stringify(ids.map(id => ({
      userId:'studio-'+id, displayName:'成员'+id, organizationId:'docs', organizationName:'Docs',
      departmentId:'ops', departmentName:'运营',
    }))))
    await rename(file+'.next',file)
  }
  await publish([11,22])
  const token = crypto.randomUUID()
  const headers = id => ({authorization:'Bearer '+token, 'x-studio-user':String(id),'content-type':'application/json'})
  await withServer(join(temp, 'data'), async (request, origin) => {
    const create = async id => (await request(apiPrefix, {method:'POST',headers:headers(id),
      body:JSON.stringify({kind:'document',title:'离职隔离测试'})})).json()
    const owner = apiPrefix + '/' + (await create(11)).id
    const other = apiPrefix + '/' + (await create(22)).id
    await request(owner + '/collaborators/studio-22',{method:'PUT',headers:headers(11),body:JSON.stringify({role:'editor'})})
    const role = async () => (await request(owner+'/access',{headers:headers(22)})).json()
    assert.equal((await role()).role, 'editor')
    const stream = await request(owner+'/event-stream',{headers:headers(22)})
    const reader = stream.body.getReader()
    assert.equal((await reader.read()).done, false)
    await publish([11])
    while (!(await reader.read()).done) { /* bounded by the request timeout */ }
    for (const path of [apiPrefix,owner+'/access',owner+'/snapshot',other+'/source',other+'/snapshot']) {
      const response = await fetch(origin+path,{headers:headers(22),signal:AbortSignal.timeout(5000)})
      assert.equal(response.status,403,path)
    }
    const rejected = await fetch(origin+apiPrefix,{method:'POST',headers:headers(22),
      body:JSON.stringify({kind:'document',title:'拒绝创建'}),signal:AbortSignal.timeout(5000)})
    assert.equal(rejected.status,403)
    assert.equal((await request(owner+'/access',{headers:headers(11)})).status,200)
    await publish([11,22])
    for (let attempt = 0; attempt < 50; attempt++) {
      if (await role().then(r=>r.role==='editor').catch(()=>false)) break
      await sleep(150)
    }
    assert.equal((await role()).role,'editor')
    assert.equal((await request(other+'/snapshot',{headers:headers(22)})).status,200)
  },bin('oo-server'),{OO_STUDIO_SECRET:token,OO_DIRECTORY_FILE:file,
    OO_DIRECTORY_MEMBERS_ONLY:'1',OO_DIRECTORY_REFRESH_SECONDS:'1'})
})

test('translation checks directory membership and keeps text and credentials out of child arguments', async t => {
  const temp = await mkdtemp(join(tmpdir(), 'docs-translation-'))
  t.after(() => rm(temp, { recursive: true, force: true }))
  const file = join(temp, 'directory.json')
  await writeFile(file, JSON.stringify([{
    userId: 'studio-11', displayName: '成员11', organizationId: 'docs', organizationName: 'Docs',
    departmentId: 'ops', departmentName: '运营',
  }]))
  // This is the only executable on the test server's PATH. Never contact a provider.
  await writeFile(join(temp, 'curl'), `#!/bin/sh
set -eu
dir="$PATH"
test "$1" = "--disable"
test -z "\${OO_STUDIO_SECRET+x}"
test -z "\${OO_DATA_DIR+x}"
printf '%s\\n' "$@" >> "$dir/args"
case "$*" in
  *translate.googleapis.com*)
    /bin/cat > "$dir/google"
    if test -f "$dir/fallback"; then exit 22; fi
    printf '%s' '[[["Blue pencil","蓝色铅笔"]],null,"zh-CN"]' ;;
  *api.mymemory.translated.net*)
    /bin/cat > "$dir/mymemory"
    printf '%s' '{"responseData":{"translatedText":"Blue pencil"},"responseStatus":200}' ;;
  *) exit 1 ;;
esac
`, { mode: 0o700 })
  const secret = crypto.randomUUID()
  const text = '蓝色铅笔 & ? @ + \n第二行'
  await withServer(join(temp, 'data'), async (_, origin) => {
    const send = id => fetch(origin + '/api/translate', {
      headers: { authorization: 'Bearer ' + secret, 'x-studio-user': String(id), 'content-type': 'application/json' },
      method: 'POST', body: JSON.stringify({ text, sourceLang: 'zh-CN', targetLang: 'en' }),
      signal: AbortSignal.timeout(10000),
    })
    assert.equal((await send(22)).status, 403)
    assert.ok(!(await readdir(temp)).includes('args'))
    for (const provider of ['google', 'mymemory']) {
      if (provider === 'mymemory') await writeFile(join(temp, 'fallback'), '')
      const response = await send(11)
      assert.equal(response.status, 200)
      const translated = await response.json()
      assert.equal(translated.provider, provider)
      assert.equal(translated.translatedText, 'Blue pencil')
      assert.equal(await readFile(join(temp, provider), 'utf8'), text)
    }
    const args = await readFile(join(temp, 'args'), 'utf8')
    assert.equal(args.includes('蓝色铅笔'), false)
    assert.equal(args.includes(secret), false)
    assert.equal(args.split('q@-').length - 1, 3)
  }, bin('oo-server'), { PATH: temp, OO_STUDIO_SECRET: secret, OO_DIRECTORY_FILE: file, OO_DIRECTORY_MEMBERS_ONLY: '1' })
})

test('Studio system directory sync validates two pages before atomically changing live scopes', async t => {
  const temp = await mkdtemp(join(tmpdir(), 'docs-sync-'))
  t.after(() => rm(temp, {recursive:true, force:true}))
  const token = crypto.randomUUID(), secret = crypto.randomUUID()
  const file = join(temp, 'directory.json'), key = join(temp, 'key')
  await writeFile(key, token, {mode:0o600})
  const org = (id, parentId, tenantId = 7) => ({id,parentId,tenantId,orgName:'部门'+id})
  const orgs = [org(1,0),org(2,1),org(3,2),org(4,1),org(9,0,8)]
  const member = (id,orgId,tenantId=7,status=1) =>
    ({id,orgId,tenantId,status,nickname:'成员'+id,username:'user'+id,isOrgAdmin:true})
  const mover = member(22,3)
  const records = [member(11,1),member(33,3),member(44,9,8),member(55,3,8),member(66,3,7,0),
    ...Array.from({length:195},(_,i)=>member(100+i,null,null)),mover]
  const tenants = [{id:7,orgId:1,status:1},{id:8,orgId:9,status:1}]
  let fault='', pages=0, redirects=0
  const upstream = createHttpServer((req,res) => {
    const url = new URL(req.url,'http://127.0.0.1')
    const send = data => res.end(JSON.stringify({code:0,data}))
    if (url.pathname==='/forbidden') redirects++
    if (req.method!=='GET' || req.headers.satoken!==token) return res.writeHead(403).end()
    if (fault==='stall') return
    if (fault==='redirect') return res.writeHead(302,{location:'/forbidden'}).end()
    if (fault==='expired') return res.end(JSON.stringify({code:401,message:token}))
    if (url.pathname==='/api/system/orgs') return send(orgs)
    if (url.pathname==='/api/system/tenants/all') return send(tenants)
    if (url.pathname!=='/api/system/users' || url.searchParams.get('pageSize')!=='200') return res.writeHead(400).end()
    const pageNo = Number(url.searchParams.get('pageNo'))
    const batch = records.slice((pageNo-1)*200,pageNo*200)
    if (pageNo===2) {
      pages++
      if (fault==='partial') batch.pop()
      if (fault==='duplicate') batch[0]=records[0]
      if (fault==='unstable' && pages%2===0) batch[0]={...mover,orgId:4}
    }
    send({records:batch,total:records.length,pageSize:200,pageNo})
  })
  upstream.listen(0,'127.0.0.1')
  await once(upstream,'listening')
  t.after(()=>upstream.close())
  const base='http://127.0.0.1:'+upstream.address().port
  const run = (extra=['--output',file]) => promisify(execFile)('python3',[
    fileURLToPath(new URL('./sync-studio-directory.py',import.meta.url)),
    '--origin',base,'--token-file',key,'--root','1',...extra,
  ],{env:cleanEnv,timeout:10000})
  await run([])
  await assert.rejects(stat(file),{code:'ENOENT'})
  await run()
  const before = await readFile(file,'utf8')
  const first = (await stat(file)).mtimeMs
  await run()
  assert.equal((await stat(file)).mtimeMs, first)
  const renew=['--output',file,'--renew-unchanged']
  await run(renew)
  const renewed = (await stat(file)).mtimeMs
  assert.ok(renewed>first)
  assert.equal(await readFile(file,'utf8'),before)
  assert.equal((await stat(file)).mode&0o777,0o600)
  const directory=JSON.parse(before)
  assert.deepEqual(directory.map(row=>row.userId),['studio-11','studio-22','studio-33'])
  assert(!directory.some(row=>row.transferApprover))
  assert.deepEqual(directory[1].ancestors,[{id:'studio-dept-2',name:'部门2'}])
  assert.equal(directory[0].departmentId,'studio-dept-1')
  for (const extra of [['--interval-seconds','1'], [...renew,'--interval-seconds','0'], [...renew,'--timeout-seconds','3601']]) {
    await assert.rejects(run(extra), error => error.code === 1)
  }
  fault='stall'
  await assert.rejects(run([...renew,'--timeout-seconds','1']), /本轮读取超时/)
  assert.equal((await stat(file)).mtimeMs,renewed)
  for (fault of ['partial','duplicate','unstable','redirect','expired']) {
    pages=0
    await assert.rejects(run(renew),error=>error.code===1 && !error.stderr.includes(token))
    assert.equal((await stat(file)).mtimeMs,renewed)
    assert.equal(await readFile(file,'utf8'),before)
  }
  fault=''
  assert.equal(redirects,0)
  orgs[1].parentId=3
  await assert.rejects(run(),/循环/)
  orgs[1].parentId=1
  tenants[0].status=0
  await assert.rejects(run(),/空名单/)
  assert.equal(await readFile(file,'utf8'),before)
  tenants[0].status=1
  await withServer(join(temp,'data'),async(request,origin)=>{
    const headers=id=>({authorization:'Bearer '+secret,'x-studio-user':String(id),'content-type':'application/json'})
    const create=await request(apiPrefix,{method:'POST',headers:headers(11),body:JSON.stringify({kind:'document',title:'组织授权'})})
    const path=apiPrefix+'/'+(await create.json()).id
    await request(path+'/organization',{method:'PUT',headers:headers(11),body:JSON.stringify({
      organizationId:'studio-org-7-1',departmentId:'studio-dept-2',expectedRole:'none',role:'editor',
    })})
    const checkAccess=async (id,status,endpoint=path+'/snapshot')=>{
      for(let i=0;i<40;i++){
        const res=await fetch(origin+endpoint,{headers:headers(id),signal:AbortSignal.timeout(5000)})
        await res.body?.cancel()
        if(res.status===status)return
        if(i===39)assert.equal(res.status,status)
        await sleep(100)
      }
    }
    await checkAccess(22,200)
    await checkAccess(55,403,apiPrefix)
    mover.orgId=4
    await run()
    await checkAccess(22,403)
    await checkAccess(22,200,apiPrefix)
    await checkAccess(33,200)
    mover.status=0
    await run()
    await checkAccess(22,403,apiPrefix)
    mover.status=1
    mover.orgId=3
    await run()
    await checkAccess(22,200)
  },bin('oo-server'),{OO_STUDIO_SECRET:secret,OO_DIRECTORY_FILE:file,
    OO_DIRECTORY_MEMBERS_ONLY:'1',OO_DIRECTORY_REFRESH_SECONDS:'1'})
})

test('expired Studio roster blocks original sessions and streams until a verified publication',async t=>{
  const temp=await mkdtemp(join(tmpdir(),'docs-directory-expiry-'))
  t.after(()=>rm(temp,{recursive:true,force:true}))
  const file=join(temp,'directory.json')
  const token=crypto.randomUUID()
  const headers={authorization:'Bearer '+token,'x-studio-user':'11','content-type':'application/json'}
  const data=JSON.stringify([{userId:'studio-11',displayName:'所有者',organizationId:'docs',
    organizationName:'Docs',departmentId:'ops',departmentName:'运营'}])
  const publish=async (bytes,offset)=>{
    await writeFile(file+'.next',bytes)
    if(offset){
      const when=new Date(Date.now()+offset)
      await utimes(file+'.next',when,when)
    }
    await rename(file+'.next',file)
  }
  const env={OO_STUDIO_SECRET:token,OO_DIRECTORY_FILE:file,OO_DIRECTORY_MEMBERS_ONLY:'1',
    OO_DIRECTORY_REFRESH_SECONDS:'1',OO_DIRECTORY_MAX_AGE_SECONDS:'4'}
  await publish(data,-60000)
  const dir=join(temp,'data')
  const mustReject=async options=>assert.rejects(
    withServer(dir,async()=>assert.fail('invalid configuration started'),bin('oo-server'),options),
    /Temporary server stopped/)
  await mustReject(env)
  await publish(data)
  await mustReject({...env,OO_DIRECTORY_MEMBERS_ONLY:'0'})
  await mustReject({...env,OO_DIRECTORY_MAX_AGE_SECONDS:'1'})
  await publish(data)
  await withServer(dir,async(request,origin)=>{
    const create={headers,method:'POST',body:JSON.stringify({kind:'document',title:'目录有效期测试'})}
    const path=apiPrefix+'/'+(await (await request(apiPrefix,create)).json()).id
    const before=await (await request(path+'/snapshot',{headers})).json()
    const stream=(await request(path+'/event-stream',{headers})).body.getReader()
    assert.equal((await stream.read()).done,false)
    // Polling identical bytes cannot keep the roster alive indefinitely.
    while(!(await stream.read()).done){}
    const blocked=async (endpoint,options={headers})=>{
      const res=await fetch(origin+endpoint,{...options,signal:AbortSignal.timeout(5000)})
      assert.equal(res.status,503,endpoint)
      const body=await res.json()
      assert.equal(body.code,'directory_expired')
      assert.equal(body.retryable,true)
    }
    await blocked(apiPrefix)
    await blocked(apiPrefix,create)
    await blocked(path+'/snapshot')
    await blocked(path+'/source')
    await publish('invalid')
    await sleep(1350)
    await blocked(path+'/access')
    await publish(data,60000)
    await sleep(1350)
    await blocked(path+'/snapshot')
    await publish(data)
    const snapshot=async()=>await (await request(path+'/snapshot',{headers})).json()
    for(let i=0;i<25;i++){
      if(await snapshot().then(()=>true).catch(()=>false))break
      await sleep(100)
    }
    assert.deepEqual((await snapshot()).artifact,before.artifact)
    assert.equal((await request(path+'/access',{headers})).status,200)
  },bin('oo-server'),env)
})

test('offline verification binds every original, revision, history pointer and asset to its artifact', async (t) => {
  const temp = await mkdtemp(join(tmpdir(), 'docs-bindings-'))
  t.after(() => rm(temp, { recursive: true, force: true }))
  const original = join(temp, 'original')
  const tool = fileURLToPath(new URL('./upgrade-studio-docs.py', import.meta.url))
  const { id, other, port } = await withServer(original, async (request, origin) => {
    const create = async (kind) =>
      (
        await request(apiPrefix, {
          method: 'POST',
          headers: { 'content-type': 'application/json' },
          body: JSON.stringify({ kind, title: '迁移归属验证' }),
        })
      ).json()
    const { id } = await create('document')
    const { id: other } = await create('document')
    for (const kind of ['whiteboard', 'presentation', 'mindmap', 'spreadsheet']) await create(kind)
    const root = apiPrefix + '/' + id
    const snapshot = await (await request(root + '/snapshot')).json()
    const blockId = snapshot.artifact.payload.data.blocks[0].id
    const tx = crypto.randomUUID()
    await request(root + '/transactions', {
      method: 'POST',
      headers: { 'content-type': 'application/json', 'if-match': '"1"', 'x-transaction-id': tx },
      body: JSON.stringify({
        protocolVersion: 1,
        artifactId: id,
        transactionId: tx,
        intentId: tx,
        baseRevision: 1,
        actorId: 'dev-user',
        origin: 'local',
        commands: [
          {
            commandId: tx,
            typeId: 'document.replaceBlockText',
            payload: { type: 'replaceBlockText', blockId, content: { text: 'blue', runs: [] } },
          },
        ],
      }),
    })
    const body = new FormData()
    body.append('file', new Blob(['test bytes'], { type: 'text/plain' }), 'test.txt')
    await request(root + '/assets', { method: 'POST', body })
    return { id, other, port: new URL(origin).port }
  })
  const run = (dir, ...args) =>
    execFileSync('python3', [tool, dir, '--bin-dir', bin(''), '--port', port, '--schema-version', '36', ...args], {
      env: cleanEnv,
      stdio: 'pipe',
      encoding: 'utf8',
      timeout: 30000,
    })
  assert.match(run(original, '--verify'), /7 个 v36 快照/)
  const cases = [
    [
      'UPDATE artifacts SET source_key=(SELECT source_key FROM artifacts WHERE id=:other) WHERE id=:id',
      /原件归属/,
    ],
    ["UPDATE artifacts SET snapshot_key=:id||'/artifacts/1.json' WHERE id=:id", /当前版本/],
    [
      "UPDATE artifact_history SET before_snapshot_key=:other||'/artifacts/1.json' WHERE artifact_id=:id",
      /历史记录/,
    ],
    ['UPDATE artifact_assets SET size=size+1 WHERE artifact_id=:id', /附件登记/],
    ['UPDATE artifact_assets SET ref_count=1 WHERE artifact_id=:id', /引用计数/],
    [
      "UPDATE artifact_blob_integrity SET artifact_id=:other WHERE object_kind='snapshot' AND artifact_id=:id",
      /快照归属/,
    ],
    ["DELETE FROM artifact_blob_integrity WHERE object_kind='snapshot' AND artifact_id=:id", /快照归属/],
    ['UPDATE artifact_snapshot_asset_indexes SET artifact_id=:other WHERE artifact_id=:id', /资源索引/],
    ['DELETE FROM _sqlx_migrations WHERE version=12', /数据库迁移/],
    ['DELETE FROM _sqlx_migrations WHERE version=40', /数据库迁移 0040/],
    ["UPDATE artifacts SET tenant_id='' WHERE id=:id", /未绑定租户/],
  ]
  for (const [index, [statement, reason]] of cases.entries())
    await t.test(reason.source, async () => {
      const copy = join(temp, 'case-' + index)
      await cp(original, copy, { recursive: true })
      execFileSync(
        'python3',
        [
          '-c',
          [
            'import sqlite3,sys',
            'with sqlite3.connect(sys.argv[1]) as db:',
            ' assert db.execute(sys.argv[2],dict(id=sys.argv[3],other=sys.argv[4])).rowcount>0',
          ].join('\n'),
          join(copy, 'open-office.db'),
          statement,
          id,
          other,
        ],
        { env: cleanEnv },
      )
      const dbPath = join(copy, 'open-office.db')
      const saved = await readFile(dbPath)
      for (const mode of ['--verify', '--apply']) {
        assert.throws(
          () => run(copy, mode),
          (err) => reason.test(err.stderr),
          mode + ' ' + reason.source,
        )
        assert.deepEqual(await readFile(dbPath), saved)
        assert.ok(!(await readdir(temp)).some((name) => name.includes('.before-')))
      }
    })
  await t.test('a writer that closed before the second port check cannot lose an edit', async () => {
    const copy = join(temp, 'writer')
    await cp(original, copy, { recursive: true })
    const tools = join(temp, 'test-tools')
    await mkdir(tools)
    for (const name of ['oo-server', 'migrate-artifact-schema']) await symlink(bin(name), join(tools, name))
    // Simulate a short-lived metadata edit after the cold copy, before promotion.
    await writeFile(
      join(tools, 'rebuild-asset-references'),
      [
        '#!/usr/bin/env python3',
        'import os,sqlite3,sys',
        'with sqlite3.connect(' + JSON.stringify(join(copy, 'open-office.db')) + ') as db:',
        ' db.execute("UPDATE artifacts SET title=? WHERE id=?",("处理中更新",' + JSON.stringify(id) + '))',
        'db.close()',
        'os.execv(' + JSON.stringify(bin('rebuild-asset-references')) + ',sys.argv)',
      ].join('\n'),
      { mode: 0o700 },
    )
    assert.throws(
      () => run(copy, '--bin-dir', tools, '--apply'),
      (err) => err.stderr.includes('原目录发生变化'),
    )
    assert.ok(!(await readdir(temp)).some((name) => name.includes('.before-')))
    await withServer(copy, async (request) => {
      const meta = await (await request(apiPrefix + '/' + id)).json()
      assert.equal(meta.title, '处理中更新')
    })
  })
  await t.test('unregistered v36 edits need an independent, byte-identical backup', async () => {
    const copy = join(temp, 'early')
    await cp(original, copy, { recursive: true })
    execFileSync(
      'python3',
      [
        '-c',
        [
          'import sqlite3,sys',
          'with sqlite3.connect(sys.argv[1]) as db:',
          ' assert db.execute("DELETE FROM artifact_blob_integrity WHERE artifact_id=? AND object_kind=\'snapshot\'",(sys.argv[2],)).rowcount==2',
        ].join('\n'),
        join(copy, 'open-office.db'),
        id,
      ],
      { env: cleanEnv },
    )
    assert.throws(() => run(copy, '--apply'), err => err.stderr.includes('快照归属'))
    const trusted = join(temp, 'trusted')
    await cp(original, trusted, { recursive: true })
    const key = join('blobs', id, 'artifacts', '2.json')
    const path = join(trusted, key)
    const bytes = await readFile(path)
    const changed = Buffer.from(bytes.toString().replace('blue', 'pink'))
    assert.notDeepEqual(bytes, changed)
    assert.throws(
      () => run(copy, '--apply', '--trusted-backup', copy),
      (err) => err.stderr.includes('必须独立'),
    )
    await writeFile(path, changed)
    const args = ['--trusted-backup', trusted]
    assert.throws(
      () => run(copy, '--apply', ...args),
      (err) => err.stderr.includes('与可信备份内容不符'),
    )
    assert.deepEqual(await readFile(join(copy, key)), bytes)
    assert.ok(!(await readdir(temp)).some((name) => name.includes('.before-')))
    await writeFile(path, bytes)
    assert.match(run(copy, ...args), /补齐 2 条/)
    assert.throws(
      () => run(copy, '--verify'),
      (err) => err.stderr.includes('快照归属'),
    )
    assert.match(run(copy, '--apply', ...args), /补齐 2 条/)
    assert.match(run(copy, '--verify'), /7 个 v36 快照/)
    const prior = (await readdir(temp)).find((name) => name.startsWith('early.before-v36-'))
    assert.ok(prior)
    assert.throws(
      () => run(join(temp, prior), '--verify'),
      (err) => err.stderr.includes('快照归属'),
    )
    await withServer(copy, async (request) => {
      const snapshot = await (await request(apiPrefix + '/' + id + '/snapshot')).json()
      assert.equal(snapshot.artifact.payload.data.blocks[0].content.text, 'blue')
      assert.equal(snapshot.artifact.revision, 2)
    })
  })
  assert.match(run(original, '--verify'), /7 个 v36 快照/)
})
