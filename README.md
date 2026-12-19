# A04 多模态 AI 互动式教学智能体

面向高等数学备课的检索增强生成（RAG）项目。教师上传讲义、说明教学目标后，系统从**当前会话资料**与**全局教材库**中选取片段，用它们组织教学内容，再生成 PPTX 课件或 DOCX 教案。

[项目讲解与技术答辩清单](docs/rag-qa.md) · [检索原理与算例](docs/rag.md) · [检索源码](services/rag_service.py) · [演示提示词](showcase_prompts_ab.txt) · [版本记录](CHANGELOG.md) · [Ask Zread](https://zread.ai/Amadeus2027/a04-multimodal-teaching-agent)

## RAG 的五个设计选择

教师说“再加一道求切线的例题”时，系统既要找到与导数相关的内容，也要区分**定义和例题**。同样命中“导数”，教师上传的例题能否排到教材定义之前，取决于这次备课的要求。

| 设计 | 解决的问题 | 实现 |
| --- | --- | --- |
| 结构化分块 | 定理和适用条件可能在切片边界分开 | [先按标题分节](services/rag_service.py#L140-L182)，节内每片 360 字符、重叠 60 字符，保留标题、来源和内容类型 |
| 会话与全局资料 | 教师要复用公共教材，又要排除其他会话的讲义 | [按会话 ID 过滤](services/rag_service.py#L305-L346)，可选纳入全局库，当前会话有小幅加分 |
| 双路召回 | 近义表达和精确术语各有需求 | [归一化向量的 FAISS 内积检索](services/rag_service.py#L202-L211)与[查询词覆盖率](services/rag_service.py#L275-L292)同时参与候选合并 |
| 教学意图重排 | 主题相关的定义未必能满足出题需求 | [从修改意见提取类型偏好](services/content_service.py#L1509-L1538)，[融合两路分数并加权](services/rag_service.py#L358-L389)，相同片段合并，每个来源最多两条 |
| 后台建库与降级 | 首次向量化耗时，模型也可能加载失败 | [后台先写入词法记录，再补建全局向量](app.py#L60-L133)。向量模型加载失败时，已有文本仍可按词检索 |

[用一个可运行的对照实验看懂排序变化](docs/rag.md#只改变类型偏好会发生什么)

## 先看检索结果

在仓库根目录运行下面两条命令。默认示例只需 Python 3.11 的标准库，使用四段内置短文本，不读写已有索引，也不需要 API Key。

```bash
python -m examples.rag_demo
python -m examples.rag_demo --session-only
```

默认查询是“导数 例题”，并指定优先查找案例。第一条命令返回两条结果。

| 排名 | 来源 | 内容 | 词法模式得分 |
| --- | --- | --- | ---: |
| 1 | 当前会话 · lesson.txt | 求曲线 y = x² 在 x = 2 处的切线 | 0.4600 |
| 2 | 全局教材 · concepts.txt | 导数的定义 | 0.1900 |

加上 `--session-only` 后只保留第一条。另一会话也有一道导数例题，两次都不会返回。这个例子用来检查**检索范围和排序**，得分不代表回答正确率。

安装完整依赖后可运行 `python -m examples.rag_demo --hybrid`，在临时目录中创建 FAISS 索引。首次使用可能下载 MiniLM。若模型加载失败，输出会显示 `mode: lexical`。

## 从资料到课件

```mermaid
flowchart TD
    A["教师上传的讲义、图片或视频"] --> B["解析并按会话入库"]
    C["RAG 目录中的公共资料"] --> D["后台词法入库与向量化"]
    B --> E["向量与词法检索"]
    D --> E
    F["课程主题、重难点与修改意见"] --> G["构造查询与类型偏好"]
    G --> E
    E --> H["合并评分、去重、限制单一来源"]
    H --> I["按来源组织提示词并生成教学内容"]
    I --> J["PPTX 课件或 DOCX 教案"]
```

| 想了解什么 | 源码入口 |
| --- | --- |
| 全局资料和用户上传如何分开 | [app.py](app.py) 中的 `_bootstrap_builtin_rag_async`、`upload_files` |
| PDF、Word、PPT、图片和视频如何转成文本 | [file_parser.py](services/file_parser.py) 和 [audio_transcriber.py](services/audio_transcriber.py) |
| 如何切片、过滤会话、融合得分 | [rag_service.py](services/rag_service.py) 中的 `_prepare_chunks`、`search` |
| “再加一道例题”如何影响检索与生成 | [content_service.py](services/content_service.py) 中的 `_compose_search_plan`、`_build_instruction_bundle`、`_build_package` |
| 课件、教案与可选演示视频如何导出 | [document_service.py](services/document_service.py)、[interactive_service.py](services/interactive_service.py)、[video_renderer.py](services/video_renderer.py) |

## 运行完整应用

以下以 Windows PowerShell 和 Python 3.11 为例。在仓库根目录执行，使用虚拟环境中的 Python，无需修改 PowerShell 执行策略。

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
if (-not (Test-Path .env)) { Copy-Item .env.example .env }
# 如需在线生成，编辑 .env，填写 LLM_API_KEY
.\.venv\Scripts\python.exe -m flask --app app run --host 127.0.0.1 --port 5000 --no-reload
```

打开 [本地页面](http://127.0.0.1:5000)，新建会话，上传参考材料，再输入下面的需求。

> 给大一学生讲导数的几何意义。知识点包括差商、割线与切线，难点是从割线斜率过渡到极限。安排 1 课时，风格简洁，加入一道求切线的例题。

确认课程主题、知识点、重难点、课时和风格后，选择模板并生成课件或教案。可以继续输入“把例题改成学生先算、教师再讲评”，观察修改后的内容。更多示例见 [演示提示词](showcase_prompts_ab.txt)。

- **在线生成**使用 [OpenAI 兼容接口](services/llm_client.py)。没有密钥时会使用内置回退内容。启用在线模型后，教学需求、资料摘要和检索片段可能发往所配置的服务，请使用允许分享的材料。
- **演示视频**需另行执行 `.\.venv\Scripts\python.exe -m playwright install chromium`。视频音轨转写需配置 [Vosk 中文模型](https://alphacephei.com/vosk/models)。首次使用 OCR 或向量模型可能需要下载权重。
- **本地运行**时，会话状态保存在内存中。`uploads/`、`outputs/`、`vector_store/` 分别保存上传文件、导出结果和索引。重启应用不会自动清理这些目录。直接运行 `python app.py` 会监听所有网络接口，单机演示建议使用上面的启动命令。
- **仓库目录**中，[`RAG/`](RAG/) 保存公共资料，[`ppt_format/`](ppt_format/) 保存课件模板。`static/generated_ppt_previews/` 和 `static/template_thumbs/` 是运行时生成目录，已有历史文件仍受 Git 跟踪。提交前请检查差异，避免意外提交本次生成的内容。

<details>
<summary>配置项与默认值</summary>

| 变量 | 默认值 | 说明 |
|------|--------|------|
| `LLM_API_KEY` | — | 在线生成所需的密钥 |
| `LLM_API_BASE` | `https://api.deepseek.com/v1` | API 地址 |
| `LLM_MODEL` | `deepseek-chat` | 模型名称 |
| `LLM_TIMEOUT_SECONDS` | `90` | LLM 请求超时（秒） |
| `VOSK_MODEL_PATH` | — | Vosk 中文模型路径（启用视频音轨转写） |
| `INTERACTIVE_CLIP_DURATION_SECONDS` | `18` | 知识演示视频时长（秒） |
| `INTERACTIVE_MAX_VIDEOS` | `1` | 每次生成最大演示视频数 |
| `ENABLE_TEMPLATE_COM_THUMBNAIL` | `0` | 启用 PowerPoint COM 缩略图导出 |
| `INTERACTIVE_RENDER_TIMEOUT_SECONDS` | `45` | 演示视频渲染超时（秒） |

</details>

## 检索测试

```bash
python -m unittest discover -s tests -v
```

[测试用例](tests/test_rag.py)覆盖分块重叠、会话过滤、空查询、类型加分、去重和来源上限、固定向量分数下的融合。安装 `faiss-cpu` 后还会测试向量升级、持久化和重载。测试不调用在线模型。
