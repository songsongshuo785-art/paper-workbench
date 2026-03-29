# paper-workbench

基于项目事实和代码仓库上下文的论文草稿与修订工作台。

`paper-workbench` 不是“凭空自动写论文”的工具，而是把已有论文草稿、项目代码、配置、实验结果和人工审批串成一个可控的论文工作流。它更适合这些任务：

- 基于代码仓库事实重写论文章节
- 对章节改写结果做审校和质量门控
- 管理审批状态和版本化输出
- 检查公式、引用、证据和格式问题
- 在需要时联动 `paper_mcp_server` 把引用、交叉引用和 Word 文档结构真正落地

## 核心定位

- project-grounded academic drafting
- human-in-the-loop paper revision workflow
- code-and-document linked paper workbench

## 当前能力

### 项目事实与证据

- 注册项目
- 扫描项目目录并构建事实索引
- 读取代码、配置、实验输出和文献包
- 将事实和证据组织成可追溯的工作区结构

### 论文章节工作流

- 列出 docx 的章节与 section id
- 按章节改写正文
- 保留对标题、公式占位、参考文献等边界的控制
- 审校章节 revision
- 记录审批结果
- 导出当前稿、审批通过稿或合并快照

### 文献与引用落地

- 扫描 `[[CITE:...]]` 标记
- 规划参考文献条目与正文引用动作
- 用现有 Word MCP 能力把这些动作落地成真实文献条目和引用字段

### Word / MathType / REF 联动

仓库中当前保留了 `paper_mcp_server` 目录，作为工作台与 Word 文档操作之间的集成层。  
这意味着 `paper-workbench` 目前既可以做纯工作流处理，也可以在需要时直接联动：

- 真实 MathType 对象处理
- 真实 Word REF / 书签交叉引用
- 参考文献插入与修复
- 论文格式审计与整理

## 典型流程

1. 注册项目并构建项目事实索引
2. 读取待处理的论文 docx
3. 按章节生成 revision
4. 审校章节质量并记录审批
5. 导出阶段稿或审批通过稿
6. 如有 `[[CITE:...]]` 标记，再把引用和参考文献真正落地到 Word

## 代码结构

- `paper_core/`: 工作流核心
- `paper_mcp_server/`: 当前保留的 Word / MathType / REF 集成实现
- `format_profiles/`: 导出与格式检查配置
- `tests/`: 测试
- `使用说明_项目事实论文工作台.md`: 详细使用说明
- `目标系统定义稿_完成态长什么样.md`: 设计说明与目标状态

## 当前状态

这个仓库目前更像“可运行的工作台代码库”，不是已经完全打磨完毕的独立发布包。  
如果你只是想使用工作流主线，建议先从：

- `paper_core/cli.py`

开始阅读。

## 相关关系

- `word-mathtype-mcp` 更像底层 Word 文档基础设施
- `paper-workbench` 更像基于项目事实的论文生产工作流

