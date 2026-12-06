# PPTX Motion Audit｜PPT 动画结构校验

一个只读、无第三方依赖的 Python CLI。按 **PPTX 真实放映顺序**读取各页，报告 Morph 切换模式、备用切换、相邻页的显式对象对、页内动画目标，以及本地媒体引用是否存在。不会修改演示文稿、解压到磁盘、打开外链或调用 WPS / PowerPoint。

## 开始

```text
python skills/pptx-motion-audit/scripts/audit.py "your-deck.pptx"
python skills/pptx-motion-audit/scripts/audit.py "your-deck.pptx" --require-morph
```

需要 Python 3.10 或更新；已在 Windows 的 Python 3.12 验证。输出 JSON 到标准输出，可由终端重定向。退出码 `0` 表示未发现该工具定义的阻断错误（可以有警告）；`2` 表示无法解析、发现阻断错误或不满足 `--require-morph`。

### 如何读结果

- `slides_with_morph` 是带 Morph 标记的页数，`slide` 是呈现顺序。现代 Morph 可以有备用切换；把一个切换分支误读成多个动画会高估覆盖。
- `explicit_same_type_pairs_from_previous` 只统计相邻页同名同类且各页唯一的 `!!` 对；不统计 PowerPoint 的隐式匹配，也不代表复杂对象一定能平滑移动。参见 [Microsoft Morph 对象命名规则](https://support.microsoft.com/en-gb/powerpoint/morph-transition-tips-and-tricks)与 [MS-PPTX：Morph 模式定义](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/22e711ee-35a7-42cb-b87c-1c277ec11070)。
- `media_references` 数的是 XML 引用而不是不同视频文件；同一视频可能有两处引用。检查部件是否存在，不校验编解码、内容、播放时长或自动播放。
- `playback: not_tested` 永远不替代实机放映验收。此工具不做完整的 OOXML Schema 合规性、画面排版或兼容性判断。

## 合成测试

```text
python -B -m unittest discover -s tests -v
python examples/demo_package.py synthetic.pptx
python skills/pptx-motion-audit/scripts/audit.py synthetic.pptx --require-morph
```

示例生成的是只用于解析回归的最小包：两页的内部编号和呈现顺序刻意不同，第二页带 Morph 和淡入备用切换。它不是用于放映的排版成品，可能不会在 PowerPoint 中打开。不包含现有项目的真实幻灯片、视频、WPS/生成模型工作流或私有素材。

## 给 Codex 使用

将完整的 `skills/pptx-motion-audit/` 复制到目标项目的 `.agents/skills/` 后，在新聊天调用 `$pptx-motion-audit`。普通 CLI 不需要安装 Skill。此工具只有一种本地工作流，不另加插件、MCP 或安装器。源码采用 [MIT 许可证](LICENSE)。
