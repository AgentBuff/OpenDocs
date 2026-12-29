import assert from 'node:assert/strict'
import { mediaPng } from '../../web/apps/editor/e2e/support/mediaFixture.ts'

// Synthetic Office content through the actual X clipboard and browser paste UI.
// Do not mock DataTransfer or navigator.clipboard here.
export async function verifySystemClipboard({ browser, desktop, expect, office, owner, id, read }) {
  const page = await browser.newPage({
    permissions: ['clipboard-read', 'clipboard-write'],
    locale: 'zh-CN',
    viewport: { width: 1440, height: 900 },
  })
  const [name, value] = owner.cookie.split('=')
  await page.context().addCookies([{ name, value, url: office, httpOnly: true }])
  const rows = page.locator('.block-row__content')
  const saved = () => expect(page.locator('.editor__status')).toHaveText('所有更改已保存', { timeout: 15000 })
  let uploads = 0
  page.on('request', (r) => {
    if (r.method() === 'POST' && r.url().endsWith('/assets')) uploads++
  })
  const html =
    '<p class="MsoNormal">开头</p><!--[if gte vml 1]><v:shape id="image-one" style="position:absolute;width:72pt;height:36pt;margin-left:24pt;margin-top:12pt;mso-position-horizontal-relative:column;mso-position-vertical-relative:text"><v:imagedata src="file:///image001.png" o:title="图例"/></v:shape><![endif]--><p>结尾</p>'
  const formats = {
    'text/html': html,
    'text/rtf': '{\\rtf1\\ansi {\\pict\\pngblip ' + mediaPng.toString('hex') + '}}',
    UTF8_STRING: '开头结尾',
  }
  try {
    await page.goto(office + '/?doc=' + id)
    await rows.first().click()
    await page.keyboard.type('abc')
    await page.keyboard.press('Enter')
    await page.keyboard.type('def')
    await expect(rows).toHaveText(['abc', 'def'])
    await saved()
    const original = (await read()).payload
    const select = async () => {
      await page.bringToFront()
      await rows.last().click()
      await page.keyboard.press('Home')
      await page.keyboard.press('ArrowRight')
      await page.keyboard.press('ArrowRight')
      for (let i = 0; i < 5; i++) await page.keyboard.press('Shift+ArrowLeft')
      return rows.evaluateAll(([first, last]) => {
        const selection = window.getSelection()
        if (!first.contains(selection.focusNode) || !last.contains(selection.anchorNode)) throw Error('反选未跨段')
        const rect = selection.getRangeAt(0).getClientRects()[0]
        const x = rect.left + rect.width / 2, y = rect.top + rect.height / 2
        if (!first.contains(document.elementFromPoint(x, y))) throw Error('反选文字被遮挡')
        return { x, y }
      })
    }
    const pasteItem = page.getByRole('menuitem', { name: '粘贴', exact: true })
    const openMenu = async point => {
      await page.mouse.click(point.x, point.y, { button: 'right' })
      await expect(page.getByRole('menu', { name: '文档右键菜单' })).toBeVisible()
      await expect(pasteItem).toBeEnabled()
    }
    for (const native of [false, true]) {
      const label = native ? 'keyboard' : 'menu'
      await desktop.setClipboard(native ? formats : { ...formats, 'image/png': mediaPng })
      const types = await page.evaluate(async () => (await navigator.clipboard.read())[0].types)
      console.log(label, 'clipboard.read()', types)
      assert.ok(types.includes('text/html'))
      if (native && !types.includes('text/rtf') && !types.includes('image/png')) {
        // Async clipboard can hide the RTF bytes exposed to a trusted Ctrl+V.
        const before = await read()
        const count = uploads
        const point = await select()
        await openMenu(point)
        page.once('dialog', (d) => d.accept())
        await pasteItem.click()
        await expect(page.getByText(/右键粘贴缺图时请尝试键盘粘贴/)).toBeVisible()
        assert.deepEqual(await read(), before)
        assert.equal(uploads, count)
      }
      for (const accept of [false, true]) {
        if (native)
          await page.evaluate(() => {
            document.addEventListener(
              'paste',
              (e) => {
                window.nativePaste = { trusted: e.isTrusted, types: Array.from(e.clipboardData.types) }
              },
              { capture: true, once: true },
            )
          })
        const count = uploads
        const before = await read()
        const point = await select()
        if (!native) await openMenu(point)
        const dialog = page.waitForEvent('dialog', { timeout: 10000 }).then(async (d) => {
          const text = d.message()
          if (accept) await d.accept()
          else await d.dismiss()
          assert.match(text, /浮动图片/)
        })
        await Promise.all([dialog, native ? desktop.sendKeys('ctrl+v') : pasteItem.click()])
        if (!accept) {
          await expect(rows).toHaveText(['abc', 'def'])
          assert.equal(uploads, count)
          assert.deepEqual(await read(), before)
          await expect(page.getByRole('menu', { name: '文档右键菜单' })).toHaveCount(0)
          continue
        }
        await expect(page.locator('.block-image')).toHaveCount(1)
        assert.equal(uploads, count + 1)
        if (native) {
          const event = await page.evaluate(() => window.nativePaste)
          console.log('native', event)
          assert.ok(event.trusted && event.types.includes('text/rtf'))
        }
        await saved()
        const snapshot = await read()
        assert.equal(snapshot.revision, before.revision + 1)
        const model = snapshot.payload.data
        const blocks = model.root.map((key) => model.blocks.find((b) => b.id === key))
        assert.deepEqual(
          blocks.map((b) => b.content?.text ?? b.kind.type),
          ['a', '开头', 'image', '结尾', 'f'],
        )
        const picture = blocks[2].data.data
        assert.equal(picture.alt, '图例')
        assert.deepEqual([picture.size.width, picture.size.height], [96, 48])
        assert.deepEqual(picture.placement, { offsetX: 32, offsetY: 16 })
        await desktop.capture('paste-' + label)
        await page.keyboard.press('Control+z')
        await expect(rows).toHaveText(['abc', 'def'])
        await saved()
        assert.deepEqual((await read()).payload, original)
        await page.keyboard.press('Control+Shift+z')
        await expect(page.locator('.block-image')).toHaveCount(1)
        await saved()
        await page.reload()
        await expect(page.locator('.block-image')).toHaveCSS('margin-left', '32px', { timeout: 15000 })
        assert.deepEqual((await read()).payload, snapshot.payload)
        await page.getByRole('button', { name: '撤销', exact: true }).click()
        await expect(rows).toHaveText(['abc', 'def'])
        await saved()
        assert.deepEqual((await read()).payload, original)
      }
    }
  } catch (error) {
    await desktop.capture('paste-failure')
    throw error
  } finally {
    await page.close()
  }
}
