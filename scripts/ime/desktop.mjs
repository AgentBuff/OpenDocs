// This helper never joins a host display, mounts a user profile, or opens
// a container port. Playwright forwards only the temporary Docs gateway.
import { execFile, spawn } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { once } from 'node:events'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { createServer } from 'node:net'
import { dirname, join } from 'node:path'
import { createInterface } from 'node:readline'
import { promisify } from 'node:util'
import assert from 'node:assert/strict'

const run = promisify(execFile)
const requireWeb = createRequire(new URL('../../web/package.json', import.meta.url))
const pw = createRequire(requireWeb.resolve('@playwright/test')).resolve('playwright')
const core = dirname(createRequire(pw).resolve('playwright-core/package.json'))

// Relay the browser's local automation socket over Docker stdin/stdout.
function tunnel(id, port, socket) {
  const relay = spawn(
    'docker',
    [
      'exec',
      '-i',
      id,
      'node',
      '-e',
      'const s=require("net").connect(Number(process.argv[1]),"127.0.0.1");process.stdin.pipe(s).pipe(process.stdout);s.on("close",()=>process.exit())',
      port,
    ],
    { stdio: ['pipe', 'pipe', 'inherit'] },
  )
  relay.stdin.on('error', () => socket.destroy())
  socket.on('error', () => socket.destroy())
  socket.on('close', () => relay.kill())
  relay.on('exit', () => socket.destroy())
  socket.pipe(relay.stdin)
  relay.stdout.pipe(socket)
}

export async function withDesktop(chromium, office, test) {
  const gateway = new URL(office)
  assert.equal(gateway.hostname, '127.0.0.1')
  assert.ok(gateway.port)
  const id = 'docs-ime-' + randomUUID()
  const command = async (args, opts = {}) =>
    (await run('docker', args, { timeout: 30000, maxBuffer: 12_000_000, ...opts })).stdout
  const inside = (args, opts) => command(['exec', id, ...args], opts)
  const sendKeys = (...keys) => inside(['xdotool', 'key', '--delay', '105', ...keys])
  const ime = async (...args) =>
    (
      await inside([
        'sh',
        '-ec',
        'export DBUS_SESSION_BUS_ADDRESS="$(cat "$XDG_RUNTIME_DIR/bus")"; exec fcitx5-remote "$@"',
        'ime',
        ...args,
      ])
    ).trim()
  const evidence = process.env.OO_IME_EVIDENCE
  const record = async (name, data) => {
    if (!evidence) return
    await mkdir(evidence, { recursive: true, mode: 0o700 })
    await writeFile(join(evidence, name), data, { mode: 0o600, flag: 'wx' })
  }
  const capture = async (name) => {
    if (evidence)
      await record(name + '.png', await inside(['import', '-window', 'root', 'png:-'], { encoding: 'buffer' }))
  }
  let server, browser, desktop
  // Chromium reports offline with only loopback. Give the desktop a private
  // interface with no host bridge address, default route or other peers.
  await command([
    'network',
    'create',
    '--internal',
    '--opt',
    'com.docker.network.bridge.gateway_mode_ipv4=isolated',
    id,
  ])
  let running = false
  try {
    await command([
      'run',
      '--pull=never',
      '-d',
      '--rm',
      '--init',
      '--network',
      id,
      '--shm-size',
      '1g',
      '--name',
      id,
      'open-office-ime:bookworm',
    ])
    running = true
    await command(['cp', core, id + ':/tmp/pw'])
    // docker cp preserves a restrictive install umask but changes the owner
    // to root. Grant read/traverse on this disposable copy only.
    await command(['exec', '--user', '0', id, 'chmod', '-R', 'a+rX', '/tmp/pw'])
    desktop = spawn(
      'docker',
      ['exec', '-i', id, 'sh', '-ec', 'mkdir -m 700 "$XDG_RUNTIME_DIR" && exec dbus-run-session -- sh -s'],
      { stdio: ['pipe', 'pipe', 'inherit'] },
    )
    desktop.stdin.end(await readFile(new URL('desktop.sh', import.meta.url)))
    const lines = createInterface({ input: desktop.stdout })
    const timer = setTimeout(() => desktop.kill(), 30000)
    let endpoint
    try {
      for await (const line of lines) {
        if (line.startsWith('Listening on ws://')) {
          endpoint = new URL(line.slice('Listening on '.length))
          break
        }
        console.log(line)
      }
    } finally {
      clearTimeout(timer)
    }
    assert.ok(endpoint, 'Chromium desktop did not start')
    server = createServer((socket) => tunnel(id, endpoint.port, socket))
    server.listen(0, '127.0.0.1')
    await once(server, 'listening')
    const wsEndpoint = 'ws://127.0.0.1:' + server.address().port + endpoint.pathname
    browser = await chromium.connect(wsEndpoint, {
      exposeNetwork: gateway.host,
      timeout: 15000,
      headers: { 'x-playwright-launch-options': JSON.stringify({ headless: false }) },
    })
    const compose = async ({ writer, input, select, expect, noCommit, draftEmpty }) => {
      await writer.bringToFront()
      await writer.evaluate(() => {
        window.imeTrace = []
        for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'input']) {
          document.addEventListener(
            type,
            (event) => {
              if (event.target.getAttribute('aria-label') === '直接输入修订') {
                window.imeTrace.push({
                  type,
                  data: event.data,
                  trusted: event.isTrusted,
                  value: event.target.value,
                })
              }
            },
            true,
          )
        }
      })
      const trace = () => writer.evaluate(() => window.imeTrace)
      const ends = async () => (await trace()).filter((e) => e.type === 'compositionend').map((e) => e.data)
      const start = async (text, n) => {
        await select()
        await ime('-s', 'pinyin')
        await expect.poll(() => ime('-n')).toBe('pinyin')
        await sendKeys(...text)
        await expect.poll(async () => (await trace()).filter((e) => e.type === 'compositionstart').length).toBe(n)
        assert.equal((await ends()).length, n - 1)
        await draftEmpty()
        await noCommit()
        await capture(text)
      }
      try {
        await start('xia', 1)
        await sendKeys('Escape')
        await expect.poll(ends).toEqual([''])
        await expect(input).toHaveValue('')
        await draftEmpty()
        await noCommit()
        await sendKeys('Escape')
        await expect(input).toHaveCount(0)
        await start('shengxia', 2)
        await sendKeys('4')
        await expect.poll(ends).toEqual(['', '盛夏'])
        await expect(input).toHaveValue('盛夏')
        // Debian Chromium 156 marks compositionend untrusted even in a plain textarea.
        const events = await trace()
        assert.ok(events.filter((e) => e.type !== 'compositionend').every((e) => e.trusted))
        for (const data of ['xia', 'sheng xia', '盛夏']) {
          assert.ok(events.some((e) => e.type === 'input' && e.data === data && e.trusted))
        }
        await capture('committed')
        await ime('-c')
      } finally {
        const events = await trace()
        await record('composition.json', JSON.stringify(events, null, 2))
        console.log(
          'System IME',
          JSON.stringify(events.filter((e) => e.type !== 'input').map((e) => [e.type, e.data])),
        )
      }
    }
    // Only the test container owns this X selection. The user desktop
    // is not involved in reading or writing any of these MIME types.
    const setClipboard = async (formats) => {
      const source = await readFile(new URL('clipboard.py', import.meta.url), 'utf8')
      const clip = spawn('docker', ['exec', '-i', id, 'python3', '-c', source], {
        stdio: ['pipe', 'pipe', 'inherit'],
      })
      const data = Object.entries(formats).map(([type, value]) => [type, Buffer.from(value).toString('base64')])
      clip.stdin.end(JSON.stringify(Object.fromEntries(data)))
      const ready = createInterface({ input: clip.stdout })
      const timer = setTimeout(() => clip.kill(), 10000)
      try {
        for await (const line of ready) {
          if (line === 'ready') return
        }
        throw new Error('Unable to offer clipboard formats to X11')
      } finally {
        clearTimeout(timer)
      }
    }
    return await test(browser, { compose, sendKeys, setClipboard, capture })
  } finally {
    await browser?.close().catch(() => {})
    server?.close()
    desktop?.kill()
    try {
      if (running) await command(['rm', '-f', id])
    } finally {
      await command(['network', 'rm', id])
    }
  }
}
