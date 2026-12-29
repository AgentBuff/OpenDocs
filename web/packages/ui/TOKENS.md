# Open Office Token 与主题指南

UI Token 使用 `--oo-*` 命名空间，并按四层组织：

```text
primitive → semantic → component → product
```

## 四层职责

1. **Primitive**：字号、间距、圆角、阴影、动效、尺寸和 z-index。例如
   `--oo-space-4`、`--oo-radius-md`、`--oo-motion-normal`。
2. **Semantic**：颜色、表面、边框、文字、强调色、品牌铭牌与状态语义，例如
   `--oo-color-canvas`、`--oo-color-stage`、`--oo-color-surface`、`--oo-color-paper`、
   `--oo-color-editor-bg`、`--oo-color-text`、`--oo-color-text-inverse`、`--oo-color-accent`、
   `--oo-color-brand-plate-start`、`--oo-color-danger`。三套配色仅替换这一层的值。
3. **Component**：组件的高度、内边距、焦点环、开关轨道和层级，例如 `--oo-toolbar-height`、
   `--oo-menu-item-height`、`--oo-focus-ring`。
4. **Product**：文档页宽、Block gutter、代码行号宽度等只属于产品组合的参数，应由
   `web/apps/editor` 在自己的作用域提供，不能反向写入基础组件行为。

## 三套 Alma 配色体系

| 主题名 (`ThemeName`) | 短键 (`ThemeShortKey`) | 名称 | 模式 (`ThemeMode`) | 画布 / 舞台 / 卡片 | 主控件强调色 / 反色字 |
| --- | --- | --- | --- | --- | --- |
| `office-light` | `light` | 纯净白 | `light` | `#f6f6f7` / `#ffffff` / `#ffffff` | `#18181b` / `#ffffff` |
| `office-dark` | `dark` | 深邃黑 | `dark` | `#121214` / `#17171a` / `#1c1c1f` | `#f4f4f5` / `#111113` |
| `office-soft` | `soft` | 柔光暖 | `light` | `#f1ede4` / `#faf7f1` / `#fffdf9` | `#38322b` / `#fffdf9` |

- `office-light`、`office-dark`、`office-soft` 是正式主题名；`compact`、`default`、`comfortable`
  是独立密度。不要把密度拼进主题名称。
- `office-dark` 使用中性哑光黑与高对比哑光白主控件（`#f4f4f5` 配 `#111113` 墨黑字），禁止蓝灰底色或霓虹发光阴影。
- `office-soft` 是低眩光暖宣纸护眼主题（`#f1ede4` 画布 + `#fffdf9` 卡片 + `#38322b` 浓咖主控件）。
- `normalizeThemeName` 负责将历史或短键值（`light`/`pearl`、`dark`/`bluebuff`、`soft`/`mint`）归并为三套正式主题名。

## 写样式的规则

- 组件样式只能读取语义/组件 Token；不能直接写十六进制颜色、蓝灰阴影或固定主题动效。
- 新 Token 先说明所属层级、用途和三套配色/密度行为，再加入 `theme.css`。
- `ThemeProvider` 通过 `.oo-theme-root`、`oo-theme--<theme>`、`oo-theme--<mode>`（柔光暖附带 `oo-theme--soft`）、
  `data-theme`、`data-skin` 和 `data-density` 提供作用域；`ThemeRuntime` 同步
  `document.documentElement` 的 `data-theme`、`data-oo-theme`、`.dark` 与 `colorScheme` 并监听跨标签页 `storage` 事件。
- 主按钮保持哑光质感，不使用夸张投影；所有交互控件需在三套配色下保持清晰对比度。
- 动效必须尊重 `prefers-reduced-motion: reduce`。已有控件/浮层与 `ThemeSwitcher` 均会关闭关键动画，新组件也必须覆盖自己的 transition/animation。

## 自定义主题

产品可以在自己的作用域覆盖语义/组件 Token：

```css
.my-product-theme {
  --oo-color-accent: #18181b;
  --oo-toolbar-height: 42px;
}
```

覆盖只能改变视觉值，不能改变键盘、ARIA、受控状态或 Overlay 生命周期。禁止复制整套
`theme.css`；这样会让新 Token 无法统一演进。

## 验证

主题变更至少需要：`office-light`/`office-dark`/`office-soft`、三种 density、规范化与循环切换、
`ThemeSwitcher` 下拉交互、focus-visible、disabled 和 reduced-motion 契约测试；编辑器产品还要执行浏览器回归，确认主题切换不改变 block tree、snapshot 或命令。
