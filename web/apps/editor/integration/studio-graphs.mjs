// Run only against an isolated, local Studio database. Creates test materials and a chat session.
import { testAgent } from './studio-test-agent.mjs'
import { chromium, expect } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { mediaPng } from '../e2e/support/mediaFixture.ts'

const base = new URL(process.env.STUDIO_TEST_URL || 'http://127.0.0.1:5175')
const password = process.env.STUDIO_TEST_PASSWORD
assert(['localhost', '127.0.0.1'].includes(base.hostname) && password,
  'Use an isolated loopback Studio and supply STUDIO_TEST_PASSWORD.')
const stamp = Date.now()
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
const bytes = async (id,version) => Buffer.from(await (await http('/data/materials/'+id+'/download?versionId='+version)).arrayBuffer())
token = (await api('/auth/login',post({username:process.env.STUDIO_TEST_USER || 'admin',password}))).token
const fixture = process.env.STUDIO_TEST_LOCAL_MODEL === '1' ? await testAgent(api,post,stamp) : null
const browser = await chromium.launch()
try {
  const page = await browser.newPage({viewport:{width:1536,height:960}})
  page.setDefaultTimeout(20000)
  await page.addInitScript(({origin,token}) => {
    if (location.origin === origin) localStorage.setItem('studio_token',token)
  }, {origin:base.origin,token})
  page.on('pageerror', error => console.warn(error.message))
  const bypass = []
  page.on('request', request => {
    const url = new URL(request.url())
    if (url.origin !== base.origin && url.pathname.startsWith('/api/')) bypass.push(url.pathname)
  })
  const frame = page.frameLocator('iframe[title="AgentBuff Office"]')
  const button = name => page.getByRole('button',{name,exact:true})
  const text = value => page.getByText(value,{exact:true})
  const folder = await api('/data/materials',post({name:'Graphs-'+stamp,kind:'folder',scope:'personal',parentId:0}))
  for (const format of ['mindmap.json','whiteboard.json']) {
    const mind = format === 'mindmap.json'
    const title = 'Roundtrip-'+stamp+'-'+format.split('.')[0]
    const content = mind ? '# 发布计划\n## 研发\n- 联调\n## 发布' : '调研 → 开发 → 验收\n上线'
    const label = mind ? '思维导图' : '白板'
    const nodes = frame.locator(mind ? '.mindmap-node' : '.wb-node--sticky')
    const picture = frame.locator(mind ? '.mindmap-node__image' : '.wb-image-card img').first()
    const edit = async (before,after) => {
      const node = nodes.filter({hasText:before}).first()
      await expect(node).toBeVisible({timeout:30000})
      await node.dispatchEvent('dblclick')
      const input = frame.getByRole('textbox',{name:mind?'主题文字':'便签文字'})
      await input.fill(after,{timeout:6000})
    }
    const generated = await api('/data/office-sessions/generate',post({format,name:title,text:content,parentId:folder.id}))
    assert.equal((await api('/data/materials/'+generated.materialId)).parentId,folder.id)
    const original = await bytes(generated.materialId,generated.versionId)
    const source = JSON.parse(original)
    assert.equal(source.version,1)
    if (mind) {
      const topic = name => source.model.nodes.find(n => n.content.text === name)
      assert.equal(topic('联调').parentId,topic('研发').id)
      assert.equal(topic('发布').parentId,source.model.root)
    } else {
      const edges = source.elements.filter(n => n.typeId === 'whiteboard.connector')
      assert.equal(edges.length,2)
      assert.equal(edges[0].attrs.toElementId, edges[1].attrs.fromElementId)
    }
    const name = 'Upload-'+generated.name
    const upload = () => {
      const body = new FormData()
      body.append('file',new Blob([original]),name)
      return {method:'POST',body}
    }
    const file = await api('/data/materials/upload?scope=personal&parentId=0',upload())
    const path = '/data/materials/'+file.id
    const session = await api(path+'/office-sessions',post({}))
    assert.equal(session.format,format)
    const binding = '/data/office-sessions/'+session.id
    await page.goto(new URL('/material',base).href)
    await text(name).first().click()
    await button('在线编辑').click()
    const marker = 'Edited-'+stamp
    await expect(nodes).toHaveCount(4,{timeout:30000})
    if (mind) await nodes.filter({hasText:'研发'}).click()
    const imageInput = mind ? frame.getByLabel('图片',{exact:true}) : frame.locator('input[type=file][accept*="image"]')
    await imageInput.setInputFiles({
      name:'image.png',mimeType:'image/png',buffer:mediaPng,
    })
    await expect(picture).toHaveJSProperty('naturalWidth',120,{timeout:15000})
    const attachment = Buffer.from('Studio attachment '+stamp)
    if (!mind) {
      await frame.getByLabel('白板本地文件').setInputFiles({name:'notes.txt',mimeType:'text/plain',buffer:attachment})
      await expect(frame.getByText('notes.txt',{exact:true})).toBeVisible()
    }
    await edit(mind?'发布计划':'调研',marker)
    await page.locator('.office-head').getByRole('button',{name:'保存到文件库',exact:true}).click()
    await expect(text('已保存到文件库，原版本已保留')).toBeVisible({timeout:15000})
    for (const ext of ['svg','pdf']) {
      const pending = page.waitForEvent('download')
      await button('导出 '+ext.toUpperCase()).click()
      const download = await pending
      assert.equal(download.suggestedFilename(),name.slice(0,-format.length)+ext)
      const data = await readFile(await download.path())
      assert(ext === 'pdf' ? data.toString('ascii',0,5) === '%PDF-' : data.toString().includes('<svg'))
    }
    const saved = await api(path)
    assert.equal(saved.versions.length,2)
    assert.deepEqual(await bytes(file.id,file.currentVersionId),original)
    const updated = JSON.parse(await bytes(file.id,saved.currentVersionId))
    assert(JSON.stringify(updated).includes(marker))
    assert(JSON.stringify(updated).includes(mediaPng.toString('base64')))
    if (!mind) {
      assert.equal(updated.elements.filter(n => n.typeId === 'whiteboard.connector').length,2)
      assert.deepEqual(updated.camera,source.camera)
      assert(updated.assets.some(a => a.dataBase64 === attachment.toString('base64')))
      updated.assets[0].dataBase64 = 'YQ=='
      const body = new FormData()
      body.append('file',new Blob([JSON.stringify(updated)]),'Tampered-'+name)
      const invalid = await api('/data/materials/upload?scope=personal&parentId=0',{method:'POST',body})
      const rejected = await (await http('/data/materials/'+invalid.id+'/office-sessions',post({}))).json()
      assert.notEqual(rejected.code,0,'Corrupt assets must not be imported')
    }
    const reopened = await api(path+'/office-sessions',post({}))
    assert.equal(reopened.id,session.id)
    const replay = await api(binding+'/publish',post({expectedRevision:file.revision,artifactRevision:reopened.publishedRevision,acceptLosses:false}))
    assert.equal(replay.versionId,saved.currentVersionId)
    const external = await api(path+'/versions/upload?expectedRevision='+saved.revision,upload())
    await edit(marker,'Conflict-'+stamp)
    await page.locator('.office-head').getByRole('button',{name:'保存到文件库',exact:true}).click()
    await button('另存副本').click()
    await expect(page.getByText(/已另存至个人文件库/)).toBeVisible()
    const copy = (await api('/data/materials')).find(item => item.name.startsWith('Upload-'+title+'-副本-'))
    assert(copy.name.endsWith('.'+format))
    assert.equal((await api(path)).currentVersionId,external.currentVersionId)
    const restored = await api('/data/materials/'+copy.id+'/office-sessions',post({}))
    assert.equal(restored.format,format)
    await api(path+'/trash',post({expectedRevision:external.revision}))
    await expect(text('文档访问已失效，请重新打开')).toBeVisible({timeout:12000})
    console.log('PASS',format,'import, edit, publish, replay, conflict copy, reimport and revoke')
    await page.goto(new URL('/material',base).href)
    await text(folder.name).first().click()
    await text('新建文档').first().click()
    await page.locator('.ct-presets').getByText(label,{exact:true}).click()
    const dialog = page.getByRole('dialog').filter({hasText:'在线新建文档'})
    await dialog.locator('input').first().fill('New-'+title)
    await dialog.getByLabel('图形内容').fill(content)
    await text('创建并保存').click()
    await button('在线编辑').click()
    await expect(nodes).toHaveCount(4,{timeout:30000})
    const created = (await api('/data/materials')).find(m => m.name === 'New-'+title+'.'+format)
    assert.equal(created.parentId,folder.id)
    await button('关闭在线文档').click()
    console.log('PASS',format,'SVG/PDF downloads and library creation')
    if (!fixture) continue
    const conversation = await api('/core/runtime/sessions',post({agentId:fixture.id,title:'Formats '+title}))
    await page.goto(new URL('/chat/'+fixture.id+'?sessionId='+conversation.id,base).href)
    const input = page.getByLabel('输入指令',{exact:true})
    await expect(input).toBeEnabled({timeout:15000})
    await page.getByRole('button',{name:'选择实时写作格式'}).click()
    await page.getByRole('menuitem',{name:'仅聊天'}).click()
    await input.fill('生成一篇报告')
    await input.press('Enter')
    await text('生成文档').first().click()
    await text(label).click()
    await page.getByLabel('文档名称').fill('Chat-'+title)
    await text('生成并打开').click()
    await expect(nodes.filter({hasText:'季度复盘报告'})).toBeVisible({timeout:30000})
    await expect(text('Chat-'+title+'.'+format)).toBeVisible()
    await button('关闭在线文档').click()
    await expect(page.locator('iframe[title="AgentBuff Office"]')).toHaveCount(0)
    await text('在线文档').click()
    await page.locator('.mp-row').getByText(copy.name,{exact:true}).click()
    await expect(picture).toHaveJSProperty('naturalWidth',120,{timeout:30000})
    await expect(nodes.filter({hasText:'Conflict-'+stamp})).toBeVisible()
    if (!mind) {
      const pending = page.waitForEvent('download')
      await frame.getByRole('button',{name:'下载',exact:true}).click()
      assert.deepEqual(await readFile(await (await pending).path()),attachment)
    }
    console.log('PASS',format,'chat generation, picker and reopening a copy with its image')
  }
  assert.deepEqual(bypass,[])
} finally { fixture?.close(); await browser.close() }
