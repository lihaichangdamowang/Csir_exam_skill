# 期末复习讲义 · Csir Exam Skill

把老师划定的题目、课件和教材整理成一份能背诵、能查原页、能继续追问的中文 Word 讲义。适用于遥感、植物生理学、数据结构等课程。

默认只交付本地可编辑的 Word。按章检索指定资料，不扫描整盘，不启动桌面 Word，不自动上传文件或另转 PDF。结构检查不能判断实际分页。

## 在 Codex 中使用

把下面这段话发给能访问 GitHub 并支持安装技能的 Codex。

> 请从 https://github.com/lihaichangdamowang/Csir_exam_skill 安装子目录 build-exam-notes 中的 Skill。

也可以下载仓库，将整个 [build-exam-notes](build-exam-notes) 文件夹放入课程项目的 `.agents/skills/` 下。保留子目录结构。随后在项目中提供题目和资料，按以下示例调用。

**第一次整理**

> 用 $build-exam-notes 整理我上传的第二章。只答照片里打勾的题和手写题，保留原题。优先查课件，教材补充，逐题写明文件名和页码。判断哪些难点需要图解，输出可打印的 Word。

**追问后补图**

> 用 $build-exam-notes 更新第 6 题。我能背出航向重叠和旁向重叠的定义，但分不清图上的方向。请画俯视对比图，标明飞行方向和重叠区域，保留其他题目，另存新版。

## 讲义怎么组织

| 环节 | 处理方式 |
| --- | --- |
| 选题 | 以指定的勾选、手写题和小问为准，标出无法辨认的内容 |
| 查证 | 逐题核对 PDF 页序和教材印刷页码，缺少依据时明确标出 |
| 背诵 | 优先沿用老师 PDF 的定义和列点，教材只补缺。原文不能直接回答时才做必要归纳并注明出处 |
| 配图 | 清晰原图直接用，复杂图拆开讲，文字难以讲清时再补图 |
| 打印 | A4 浅青色题头，中文宋体，西文 Times New Roman，保留可编辑正文 |

## 运行条件与边界

[SKILL.md](build-exam-notes/SKILL.md) 定义工作流程。阅读扫描件、生成插图和检查分页依赖运行环境中的相应工具。请核对重要考点的原始出处。个人课件与教材留在自己的工作区，无需提交到本仓库。

[排版脚本](build-exam-notes/scripts/render.py) 可单独运行，输入格式见主文件末尾。需要 Python 3.9+ 和 python-docx。脚本直接生成 Word 并在内存中核对正文和插图数量，检索、核实和绘图由使用该技能的助手完成。输出文件名须未被占用。插图使用输入 JSON 所在目录或其子目录内的相对路径。

```bash
python -m pip install python-docx
python build-exam-notes/scripts/render.py input.json output.docx
```
