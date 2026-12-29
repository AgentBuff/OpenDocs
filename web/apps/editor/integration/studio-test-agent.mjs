// Test-only OpenAI-compatible loopback fixture. Use with a disposable Studio profile.
import { createServer } from 'node:http'
import { once } from 'node:events'

export async function testAgent(api, post, stamp) {
  const server = createServer(async (request, response) => {
    let raw = ''
    for await (const chunk of request) raw += chunk
    const prompt = JSON.parse(raw)
    const rewrite = JSON.stringify(prompt.messages).includes('保留关键信息')
    const content = rewrite ? '项目按期交付。' : '季度复盘报告\n本季度项目已按原计划如期完成交付。'
    const meta = { id: 'chatcmpl-' + stamp, model: prompt.model, created: Math.floor(Date.now()/1000) }
    if (!prompt.stream) {
      response.writeHead(200, {'Content-Type':'application/json'})
      response.end(JSON.stringify({ ...meta, object:'chat.completion',
        choices:[{ index:0, message:{role:'assistant',content}, finish_reason:'stop' }] }))
      return
    }
    response.writeHead(200, {'Content-Type':'text/event-stream'})
    for (const delta of [{role:'assistant'}, {content}, {}]) {
      const choices = [{ index:0, delta, finish_reason:Object.keys(delta).length ? null : 'stop' }]
      response.write('data: ' + JSON.stringify({...meta, object:'chat.completion.chunk', choices}) + '\n\n')
    }
    response.end('data: [DONE]\n\n')
  })
  server.listen(0,'127.0.0.1')
  await once(server,'listening')
  server.unref()
  try {
    const name = 'Office-QA-' + stamp
    const provider = await api('/capability/models/providers',post({
      name, type:'openai', baseUrl:'http://127.0.0.1:' + server.address().port + '/v1',
      apiKey:'local-test-only', status:1,
    }))
    const model = await api('/capability/models/defs',post({
      name, modelCode:name, providerId:provider.id, capability:'chat', status:1,
    }))
    const prompt = await api('/capability/prompts',post({name,content:'协助改写文档。',status:1}))
    await api('/capability/prompts/'+prompt.id+'/publish',post({expectedRevision:1,note:'QA'}))
    const agent = await api('/core/agents',post({
      name, modelDefId:model.id,promptId:prompt.id,maxIters:4,status:1,
    }))
    await api('/core/agents/'+agent.id+'/publish',post({expectedRevision:1,note:'QA'}))
    return { id:agent.id, close:() => server.close() }
  } catch (error) {
    server.close()
    throw error
  }
}
