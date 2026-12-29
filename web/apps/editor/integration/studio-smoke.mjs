// Run only against an isolated, local Studio database. Creates test materials and a chat session.
import { testAgent } from './studio-test-agent.mjs'
import { chromium, expect } from '@playwright/test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { unzipSync, strFromU8 } from 'fflate'

const base = new URL(process.env.STUDIO_TEST_URL || 'http://127.0.0.1:5175')
const password = process.env.STUDIO_TEST_PASSWORD
assert(['localhost', '127.0.0.1'].includes(base.hostname) && password,
  'Use an isolated loopback Studio and supply STUDIO_TEST_PASSWORD.')
const stamp = Date.now()
const name = 'Studio-' + stamp + '.docx'
const raw = await readFile(new URL('../../../../fixtures/minimal.docx', import.meta.url))
const post = data => ({ method:'POST', body:JSON.stringify(data), headers:{'content-type':'application/json'} })
let token
const http = async (path, init = {}) => {
  const response = await fetch(new URL('/api'+path,base), {
    ...init, redirect:'error', headers: { ...(token ? {satoken:token} : {}), ...init.headers },
  })
  assert(response.ok, path+' HTTP '+response.status)
  return response
}
const api = async (path, init) => {
  const result = await (await http(path,init)).json()
  assert.equal(result.code,0,path+' '+result.message)
  return result.data
}
const upload = () => {
  const body = new FormData()
  body.append('file',new Blob([raw],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}),name)
  return {method:'POST',body}
}
const bytes = async (id,version) => Buffer.from(await (await http('/data/materials/'+id+'/download?versionId='+version)).arrayBuffer())
const docx = async (id,version) => strFromU8(unzipSync(await bytes(id,version))['word/document.xml'])
token = (await api('/auth/login',post({username:process.env.STUDIO_TEST_USER || 'admin',password}))).token
const file = await api('/data/materials/upload?scope=personal&parentId=0',upload())
const path = '/data/materials/'+file.id
const sessions = await Promise.all([1,2].map(() => api(path+'/office-sessions',post({}))))
assert.equal(sessions[0].id,sessions[1].id)
const binding = '/data/office-sessions/'+sessions[0].id
const denied = await (await http(binding+'/relay?method=GET&path='+encodeURIComponent('/../other/snapshot'),{method:'POST'})).json()
assert([400,403].includes(denied.code))
const fixture = process.env.STUDIO_TEST_LOCAL_MODEL === '1' ? await testAgent(api,post,stamp) : null
const browser = await chromium.launch()
try {
  const page = await browser.newPage({viewport:{width:1536,height:960}})
  await page.addInitScript(({origin,token}) => {
    if (location.origin === origin) localStorage.setItem('studio_token',token)
  }, {origin:base.origin,token})
  const frame = page.frameLocator('iframe[title="AgentBuff Office"]')
  const paragraphs = frame.locator('.block-row__content[contenteditable="true"]')
  const button = name => page.getByRole('button',{name,exact:true})
  const text = value => page.getByText(value,{exact:true})
  const save = () => page.locator('.office-head').getByRole('button',{name:'保存到文件库',exact:true}).click()
  const type = async value => {
    await paragraphs.last().click()
    await page.keyboard.press('End')
    await page.keyboard.insertText(value)
  }
  const openFile = async () => {
    await page.goto(new URL('/material',base).href)
    await text(name).first().click()
    await button('在线编辑').click()
    await expect(paragraphs.first()).toHaveText('Hello, World!',{timeout:45000})
  }
  await openFile()
  await page.context().setOffline(true)
  await save()
  await expect(text('草稿尚未同步，请检查网络或解决冲突后重试')).toBeVisible()
  // Discard the offline Vite clients before reconnecting to avoid a dev-server reload.
  await page.goto('about:blank')
  await page.context().setOffline(false)
  assert.equal((await api(path)).versions.length,1)
  await openFile()
  await type(' edited')
  await save()
  await expect(text('已保存到文件库，原版本已保留')).toBeVisible({timeout:15000})
  const saved = await api(path)
  assert.equal(saved.versions.length,2)
  assert.deepEqual(await bytes(file.id,file.currentVersionId),raw)
  assert.match(await docx(file.id,saved.currentVersionId),/edited/)
  const reopened = await api(path+'/office-sessions',post({}))
  assert.equal(reopened.id,sessions[0].id)
  const replay = await api(binding+'/publish',post({expectedRevision:file.revision,artifactRevision:reopened.publishedRevision,acceptLosses:false}))
  assert.equal(replay.versionId,saved.currentVersionId)
  const outside = await api(path+'/versions/upload?expectedRevision='+saved.revision,upload())
  await type(' conflict')
  await save()
  await button('另存副本').click()
  await expect(page.getByText(/已另存至个人文件库/)).toBeVisible()
  assert.equal((await api(path)).currentVersionId,outside.currentVersionId)
  const copy = (await api('/data/materials')).find(item => item.name.startsWith('Studio-'+stamp+'-副本-'))
  assert.match(await docx(copy.id,copy.currentVersionId),/conflict/)
  await api(path+'/trash',post({expectedRevision:outside.revision}))
  await expect(text('文档访问已失效，请重新打开')).toBeVisible({timeout:10000})
  console.log('PASS DOCX import, session reuse, scoped access, publish, retry, conflict copy and revocation')

  // Optional. Requires a local test agent producing one short paragraph per prompt.
  const agentId = fixture?.id ?? Number(process.env.STUDIO_TEST_AGENT_ID)
  if (agentId) {
    const conversation = await api('/core/runtime/sessions',post({agentId,title:'Office QA '+stamp}))
    await page.goto(new URL('/chat/'+agentId+'?sessionId='+conversation.id,base).href)
    const input = page.getByLabel('输入指令',{exact:true})
    await expect(input).toBeEnabled({timeout:15000})
    await page.getByRole('button',{name:'选择实时写作格式'}).click()
    await page.getByRole('menuitem',{name:'仅聊天'}).click()
    await input.fill('生成一篇报告')
    await input.press('Enter')
    await text('生成文档').first().click()
    const title = 'Agent-'+stamp
    await page.getByLabel('文档名称').fill(title)
    await text('生成并打开').click()
    const rewrite = async () => {
      await paragraphs.last().selectText()
      await frame.getByText('让 Agent 改写选区').click()
      await expect(input).toHaveValue(/精简/)
      await input.press('Enter')
      await expect(text('提交为修订')).toBeVisible({timeout:15000})
    }
    if (fixture) {
      await rewrite()
      await type(' 补充内容')
      await text('提交为修订').click()
      await expect(text('选区已过期，请重新选中文字')).toBeVisible()
      await rewrite()
      await text('提交为修订').click()
      const reject = frame.getByText('拒绝',{exact:true}).first()
      await reject.click()
      await expect(reject).toBeHidden()
      await expect(paragraphs.last()).toContainText('补充内容')
      console.log('PASS stale selection and rejection leave the edited paragraph intact')
    }
    await rewrite()
    const original = await paragraphs.last().innerText()
    await text('提交为修订').click()
    await frame.getByText('接受',{exact:true}).first().click()
    await expect(paragraphs.last()).not.toHaveText(original)
    const replacement = await paragraphs.last().innerText()
    if (fixture) assert.equal(replacement,'项目按期交付。')
    await save()
    await expect(text('已保存到文件库，原版本已保留')).toBeVisible({timeout:15000})
    const generated = (await api('/data/materials')).find(item => item.name === title+'.docx')
    assert((await docx(generated.id,generated.currentVersionId)).includes(replacement))
    console.log('PASS chat generation, selection, suggestion, acceptance and DOCX publish')
  }
} finally { fixture?.close(); await browser.close() }
