// Run only against an isolated, local Studio database. Creates test materials and a chat session.
import { testAgent } from './studio-test-agent.mjs'
import { chromium, expect } from '@playwright/test'
import assert from 'node:assert/strict'
import { unzipSync, strFromU8 } from 'fflate'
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
  const grid = frame.getByLabel('公式栏',{exact:true})
  const slides = frame.locator('.presentation-studio__thumbnail')
  for (const format of ['xlsx','pptx']) {
    const sheet = format === 'xlsx'
    const title = 'Roundtrip-'+stamp+'-'+format
    const content = sheet ? '|项目|数量|\n|---|---|\n|交付|32|\n|文本|=1+2|' : '# 季度总结\n本季度项目\n## 后续计划\n继续跟进'
    const generated = await api('/data/office-sessions/generate',post({format,name:title,text:content}))
    const original = await bytes(generated.materialId,generated.versionId)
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
    if (sheet) {
      await expect(grid).toHaveValue('项目',{timeout:45000})
      await frame.locator('[data-cell="3:2"]').first().click()
      await grid.fill('=SUM(B2,10)')
      await grid.press('Enter')
      await expect(frame.locator('[data-cell="3:2"]').first()).toContainText('42')
      await frame.locator('[data-cell="5:3"]').first().click()
    } else await expect(slides).toHaveCount(2,{timeout:45000})
    await frame.getByRole('tab',{name:'插入',exact:true}).click()
    const toolbar = frame.getByRole('toolbar',{name:sheet?'插入':'插入工具栏',exact:true})
    const pick = page.waitForEvent('filechooser')
    await toolbar.getByRole('button',{name:'图片',exact:true}).click()
    if (sheet) await frame.getByRole('menuitem',{name:'单元格图片',exact:true}).click()
    await (await pick).setFiles({name:'chart.png',mimeType:'image/png',buffer:mediaPng})
    const picture = frame.locator(sheet ? '.ss-inline-media img' : '.presentation-studio__stage img.presentation-studio__image-content').first()
    await expect(picture).toHaveJSProperty('naturalWidth',120,{timeout:15000})
    if (sheet) {
      await frame.locator('[data-cell="0:0"]').first().click()
      await grid.fill(marker)
    } else {
      await frame.locator('.presentation-studio__stage .presentation-studio__node').filter({hasText:'季度总结'}).first().dblclick()
      await frame.getByLabel('编辑文本对象').fill(marker)
      await frame.locator('.ppt-notes-bar__input').fill('Speaker-'+stamp)
    }
    await page.locator('.office-head').getByRole('button',{name:'保存到文件库',exact:true}).click()
    await expect(text('已保存到文件库，原版本已保留')).toBeVisible({timeout:15000})
    const saved = await api(path)
    assert.equal(saved.versions.length,2)
    assert.deepEqual(await bytes(file.id,file.currentVersionId),original)
    const zip = unzipSync(await bytes(file.id,saved.currentVersionId))
    assert(Object.values(zip).some(data => Buffer.from(data).equals(mediaPng)))
    const xml = Object.entries(zip).filter(([key])=>key.endsWith('.xml')).map(([,data])=>strFromU8(data)).join('\n')
    assert(xml.includes(marker))
    if (sheet) {
      assert(xml.includes('交付') && xml.includes('=1+2'))
      assert(xml.includes('SUM(B2,10)'))
      assert(!/<f[^>]*>1\+2<\/f>/.test(xml))
    } else {
      assert(xml.includes('Speaker-'+stamp))
      assert(xml.includes('后续计划'))
    }
    const reopened = await api(path+'/office-sessions',post({}))
    assert.equal(reopened.id,session.id)
    const replay = await api(binding+'/publish',post({expectedRevision:file.revision,artifactRevision:reopened.publishedRevision,acceptLosses:false}))
    assert.equal(replay.versionId,saved.currentVersionId)
    const external = await api(path+'/versions/upload?expectedRevision='+saved.revision,upload())
    if (sheet) await grid.fill('Conflict-'+stamp)
    else await frame.locator('.ppt-notes-bar__input').fill('Conflict-'+stamp)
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
    await text(sheet?'表格 XLSX':'演示 PPTX').click()
    await page.getByLabel('文档名称').fill('Chat-'+title)
    await text('生成并打开').click()
    if (sheet) await expect(grid).toHaveValue('季度复盘报告',{timeout:30000})
    else await expect(slides).toHaveCount(1,{timeout:30000})
    await expect(text('Chat-'+title+'.'+format)).toBeVisible()
    await button('关闭在线文档').click()
    await expect(page.locator('iframe[title="AgentBuff Office"]')).toHaveCount(0)
    await text('在线文档').click()
    await page.locator('.mp-row').getByText(copy.name,{exact:true}).click()
    await expect(picture).toHaveJSProperty('naturalWidth',120,{timeout:30000})
    if (sheet) await expect(grid).toHaveValue('Conflict-'+stamp)
    else await expect(frame.locator('.ppt-notes-bar__input')).toHaveValue('Conflict-'+stamp)
    console.log('PASS',format,'chat generation, picker and reopening a copy with its image')
  }
  assert.deepEqual(bypass,[])
} finally { fixture?.close(); await browser.close() }
