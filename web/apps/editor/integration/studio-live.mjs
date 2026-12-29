// Opt in with a published real agent on a local Studio. Each case creates a
// conversation and a versioned file. This script never provisions a provider.
import assert from 'node:assert/strict'
import { chromium, expect } from '@playwright/test'
import { unzipSync, strFromU8 } from 'fflate'

const base = new URL(process.env.STUDIO_TEST_URL || 'http://127.0.0.1:5175')
const agentId = Number(process.env.STUDIO_TEST_AGENT_ID)
const password = process.env.STUDIO_TEST_PASSWORD
assert(['127.0.0.1','localhost'].includes(base.hostname) && password && agentId && !process.env.STUDIO_TEST_LOCAL_MODEL,
  'Set STUDIO_TEST_PASSWORD and STUDIO_TEST_AGENT_ID for a real local Studio session')
const streaming = process.env.STUDIO_TEST_STREAM === '1'
const stamp = process.env.STUDIO_LIVE_SUFFIX ?? String(Date.now())
let token
async function request(path, data) {
  const resp = await fetch(new URL('/api'+path,base), {
    method:data ? 'POST' : 'GET', headers:{'content-type':'application/json',...(token ? { satoken:token } : {})},
    body:JSON.stringify(data), redirect:'error',
  })
  assert(resp.ok,path+' HTTP '+resp.status)
  return resp
}
async function api(path,data) {
  const result = await (await request(path,data)).json()
  assert.equal(result.code,0,path+' '+result.message)
  return result.data
}

const cases = [
  ['docx','文档 DOCX','周末书市策划书','请为虚构的湖畔周末书市写一份面向志愿者的活动策划。首行是湖畔周末书市，另写四段话，依次说明活动亮点、布置、读者交流和雨天预案。每段50字以内，最后一段要有可以具体执行的措施。纯文本，每段一行，无空行。'],
  ['xlsx','表格 XLSX','书市物料清单','为湖畔周末书市设计四种物料，请只回复一个四列 Markdown 表格。表头严格为物料、数量、单价、用途。四个数据行，数量和单价是纯正整数，用途不超过六个字。不要合计、标题、代码围栏和解释。'],
  ['pptx','演示 PPTX','书市招募说明会','为湖畔周末书市志愿者招募生成三页讲稿。每页首行用 ## 加一个空格和一个短标题，下一行起写三条具体要点，每行不超过18个字。三页分别说阅读体验、志愿岗位、报名流程。只输出这三页，不加总标题和代码围栏。'],
  ['mindmap.json','思维导图','书市筹备脑图','请给湖畔周末书市设计筹备脑图。第一行固定为 # 湖畔周末书市，下面用三行二级标题（## 加空格）表示三个分支，每个分支下用两行短横线列表写可执行事项。每项不超过十字。只输出 Markdown 大纲，不要代码围栏。'],
  ['whiteboard.json','白板','书市现场动线','设计湖畔周末书市的入场、活动和闭场流程。只输出三行，每行三个动作，动作之间用 → 连接。每个动作不超过六个字，不加编号和标题。第一行首个动作是读者签到。'],
]
const chosen = process.argv.slice(2)
assert(chosen.every(f => cases.some(([format]) => f === format)))
token = (await api('/auth/login',{username:process.env.STUDIO_TEST_USER || 'admin',password})).token
const browser = await chromium.launch()
try {
  const page = await browser.newPage({viewport:{width:1600,height:980}})
  page.setDefaultTimeout(60000)
  await page.addInitScript(({origin,token}) => {
    if (location.origin === origin) localStorage.setItem('studio_token',token)
  },{origin:base.origin,token})
  const bypass = []
  page.on('request',req => {
    const url = new URL(req.url())
    if (url.origin !== base.origin && url.pathname.startsWith('/api/')) bypass.push(url.pathname)
  })
  const text = name => page.getByText(name,{exact:true})
  const button = name => page.getByRole('button',{name,exact:true})
  const frame = page.frameLocator('iframe[title="AgentBuff Office"]')
  const paragraphs = frame.locator('.block-row__content[contenteditable="true"]')
  for (const [format,label,topic,prompt] of cases) {
    if (chosen.length && !chosen.includes(format)) continue
    const name = topic+(stamp ? '-'+stamp : '')
    const session = await api('/core/runtime/sessions',{agentId,title:name})
    const url = new URL('/chat/'+agentId+'?sessionId='+session.id,base).href
    console.log('START',format,url)
    const input = page.getByLabel('输入指令',{exact:true})
    // Hold the session list so a fast sender cannot accidentally create a
    // new session before the one in the URL has been restored.
    const list = u => u.pathname === '/api/core/runtime/sessions' && u.searchParams.has('agentId')
    const gate = Promise.withResolvers()
    await page.route(list,async route => {
      await gate.promise
      await route.continue()
    },{times:1})
    const loading = page.waitForRequest(req => list(new URL(req.url())))
    await page.goto(url)
    await loading
    try { await expect(input).toBeDisabled() } finally { gate.resolve() }
    await expect(input).toBeEnabled({timeout:30000})
    let draft, reply
    if (streaming) {
      await button('选择实时写作格式').click()
      await page.getByRole('menuitem',{name:label,exact:true}).click()
      const preview = page.getByRole('region',{name:'实时写作'})
      let ended = false
      const finished = req => { if (req.url().endsWith('/run')) ended = true }
      page.on('requestfinished',finished)
      const writes = []
      const capture = res => {
        if (/office-sessions\/(?:generate|[^/]+\/(?:append|publish))$/.test(res.url())) {
          writes.push({res,ended})
        }
      }
      page.on('response',capture)
      await input.fill('《'+topic+'》'+prompt)
      await input.press('Enter')
      await expect(preview).toBeVisible()
      const iframe = page.locator('iframe[title="AgentBuff Office"]')
      await expect(preview.locator('.writing-body').filter({hasNotText:'智能体开始输出'}).or(iframe)).toBeVisible({timeout:120000})
      await expect(iframe).toBeVisible({timeout:90000})
      page.off('response',capture)
      page.off('requestfinished',finished)
      console.log('WRITES',format,writes.map(({res,ended})=>res.url().split('/').at(-1)+(ended ? ' final' : ' live')))
      assert(writes.length >= 3 && !writes[0].ended,'No persisted preview before SSE completion')
      for (const {res} of writes) {
        const result = await res.json()
        assert.equal(result.code,0,result.message)
      }
      draft = (await writes[0].res.json()).data
      assert.equal(draft.format,format)
      let revision = draft.publishedRevision
      reply = writes[0].res.request().postDataJSON().text
      for (const {res} of writes.slice(1,-1)) {
        assert(res.url().endsWith('/'+draft.id+'/append'))
        const body = res.request().postDataJSON()
        assert.equal(body.previous,reply)
        assert.equal(body.artifactRevision,revision)
        revision = (await res.json()).data
        reply = body.text
      }
      const last = writes.at(-1).res
      assert(last.url().endsWith('/'+draft.id+'/publish'))
      const final = (await last.json()).data
      assert.equal(final.artifactRevision,revision)
      assert(revision > draft.publishedRevision)
      draft.versionId = final.versionId
    } else {
      await button('选择实时写作格式').click()
      await page.getByRole('menuitem',{name:'仅聊天'}).click()
      await input.fill(prompt)
      await input.press('Enter')
      await text('生成文档').first().click({timeout:120000})
      if (format !== 'docx') await text(label).click()
      await page.getByLabel('文档名称').fill(name)
      const generation = page.waitForResponse(r => r.url().endsWith('/office-sessions/generate'))
      await text('生成并打开').click()
      const response = await generation
      const result = await response.json()
      assert.equal(result.code,0,result.message)
      draft = result.data
      assert.equal(draft.format,format)
      reply = response.request().postDataJSON().text
    }
    assert(reply.length > 8)
    const history = await api('/core/runtime/sessions/'+session.id+'/messages')
    assert(history.some(m => m.role === 'assistant' && m.content.trim() === reply.trim()), 'Reply missing from requested session')
    const path = '/data/materials/'+draft.materialId
    const download = async version => new Uint8Array(await (await request(path+'/download?versionId='+version)).arrayBuffer())
    const original = await download(draft.versionId)
    const lines = reply.split(/\r?\n/).map(line => line.trim()).filter(Boolean)
    const actions = lines.map(line => line.split(/\s*→\s*|\s+->\s+/).filter(Boolean))
    const connectors = actions.reduce((sum,row) => sum+row.length-1,0)
    let marker
    let edited
    let formula, total, sumCell
    if (format === 'docx') {
      await expect(paragraphs.first()).toContainText('湖畔周末书市',{timeout:45000})
      await paragraphs.last().selectText()
      const before = await paragraphs.last().innerText()
      await frame.getByText('让 Agent 改写选区').click()
      await expect(input).toHaveValue(/精简/)
      await input.press('Enter')
      await text('提交为修订').click({timeout:120000})
      await frame.getByText('接受',{exact:true}).first().click()
      await expect(paragraphs.last()).not.toHaveText(before)
      marker = (await paragraphs.last().innerText()).trim()
      assert(marker.length > 0)
      edited = paragraphs.last()
    } else if (format === 'xlsx') {
      const grid = frame.getByLabel('公式栏',{exact:true})
      await expect(grid).toHaveValue('物料',{timeout:45000})
      const rows = lines.slice(2).map(line => line.replace(/^\|/, '').split('|'))
      assert(rows.length > 0 && rows.every(row => /^\d+$/.test(row[1]?.trim())), 'Expected numeric quantities')
      const index = rows.length + 1
      total = rows.reduce((sum,row) => sum + Number(row[1]),0)
      formula = 'SUM(B2:B'+index+')'
      edited = frame.locator('[data-cell="'+index+':0"]').first()
      sumCell = frame.locator('[data-cell="'+index+':1"]').first()
      marker = '合计数量'
      await edited.click()
      await grid.fill(marker)
      await grid.press('Enter')
      await sumCell.click()
      await grid.fill('='+formula)
      await grid.press('Enter')
      await expect(sumCell).toHaveText(String(total))
    } else if (format === 'pptx') {
      await expect(frame.locator('.presentation-studio__thumbnail')).toHaveCount(3,{timeout:45000})
      marker = '开场前请志愿者领取岗位卡。'
      edited = frame.locator('.ppt-notes-bar__input')
      await edited.fill(marker)
    } else {
      const mind = format === 'mindmap.json'
      const nodes = frame.locator(mind ? '.mindmap-node' : '.wb-node--sticky')
      // A live model may supply more useful items than requested. Check
      // conversion against its actual reply, including every edge and node.
      const graph = JSON.parse(strFromU8(original))
      if (mind) {
        assert.equal(graph.model.nodes.length,lines.length)
        const branches = lines.filter(line => /^##\s/.test(line)).length
        assert(branches >= 2)
        assert.equal(graph.model.nodes.filter(n => n.parentId === graph.model.root).length,branches)
      } else {
        assert(connectors >= 2)
        assert.equal(graph.elements.filter(e => e.typeId === 'whiteboard.sticky').length,actions.flat().length)
      }
      const target = nodes.filter({hasText:mind ? '湖畔周末书市' : '读者签到'}).first()
      await expect(target).toBeVisible({timeout:45000})
      await target.dispatchEvent('dblclick')
      marker = mind ? '湖畔书市筹备计划' : '北门读者签到'
      await frame.getByRole('textbox',{name:mind?'主题文字':'便签文字'}).fill(marker)
      edited = nodes.filter({hasText:marker}).first()
    }
    await page.locator('.office-head').getByRole('button',{name:'保存到文件库',exact:true}).click()
    await expect(text('已保存到文件库，原版本已保留')).toBeVisible({timeout:20000})
    const saved = await api(path)
    assert.equal(saved.versions.length,streaming ? 3 : 2)
    assert.deepEqual(await download(draft.versionId),original)
    const bytes = await download(saved.currentVersionId)
    if (format.endsWith('.json')) {
      const graph = JSON.parse(strFromU8(bytes))
      assert(JSON.stringify(graph).includes(marker))
      if (graph.model) assert.equal(graph.model.nodes.length,lines.length)
      else assert.equal(graph.elements.filter(e => e.typeId === 'whiteboard.connector').length,connectors)
    } else {
      const xml = Object.entries(unzipSync(bytes)).filter(([name])=>name.endsWith('.xml')).map(([,data])=>strFromU8(data)).join('\n')
      assert(xml.includes(marker))
      if (format === 'xlsx') assert(xml.includes(formula))
    }
    await button('关闭在线文档').click()
    await page.goto(new URL('/material',base).href)
    await text(saved.name).first().click()
    await button('在线编辑').click()
    if (format === 'pptx') await expect(edited).toHaveValue(marker,{timeout:45000})
    else await expect(edited).toContainText(marker,{timeout:45000})
    if (sumCell) await expect(sumCell).toHaveText(String(total))
    console.log('PASS',format,saved.name,'reply chars',reply.length,'version',saved.currentVersionId)
  }
  assert.deepEqual(bypass,[])
} finally { await browser.close() }
