# scripts 目录说明

本目录存放项目辅助脚本，规则唯一源在 `.ai/`，由本目录的同步脚本分发到各 AI 工具。

## 当前脚本

### `link-ai-rules.mjs`（配套 `.bat` / `.sh`）

- **用途**：把 `.ai/rules.md` 与 `.ai/modules/*.md` 同步到各 AI IDE / AI 工具的规则路径，保证全项目只维护一份规则。
- **是否一次性**：**否**，长期复用。每次修改 `.ai/` 后运行一次；建议提交前用 `--check` 验证无漂移。
- **用法**：
  ```bash
  node scripts/link-ai-rules.mjs                    # 默认工具集，符号链接
  node scripts/link-ai-rules.mjs --tools=agents,claude
  node scripts/link-ai-rules.mjs --copy             # 无符号链接权限时生成副本
  node scripts/link-ai-rules.mjs --check            # 只检查是否同步，不写文件
  node scripts/link-ai-rules.mjs --force            # 允许覆盖已存在的普通文件
  ```
  Windows 可用 `scripts\link-ai-rules.bat ...`，Linux/macOS/Git Bash 可用 `sh scripts/link-ai-rules.sh ...`（均要求 Node 18+）。
- **处理规则**：
  1. 默认建符号链接直接指向 `.ai/`，改一处全生效；
  2. 链接失败不静默降级，收集失败项并以非 0 退出；
  3. 目标是本脚本未生成过的普通文件时**不覆盖不删除**，只提示人工处理（`--force` 才覆盖 frontmatter 类目标）；
  4. `--copy` 生成的副本带 `GEN_MARK` 标记，`--check` 据此检测内容漂移。
- **日志位置**：无落盘日志，结果直接输出到标准输出/标准错误（OK / SKIP / DRIFT / FAIL）。
- **配置项常量**（均在 `link-ai-rules.mjs` 顶部）：
  - `SOURCE_REL` / `SOURCE_ABS`：规则源路径
  - `MODULES_DIR`：子规则目录
  - `GEN_MARK`：生成物标记
  - `LINK_TARGETS` / `FRONTMATTER_TARGETS` / `MODULE_TARGETS`：各工具目标路径映射
  - `DEFAULT_TOOLS`：默认同步的工具集
  - `FRONTMATTER`：frontmatter 头部内容
- **退出码**：`0` 成功；`1` 符号链接创建失败或规则源缺失；`2` `--check` 检测到漂移；`64` 未知参数。
- **环境注意**：Windows 创建符号链接需要开发者模式或管理员权限；否则用 `--copy`，并配合 `--check` 防漂移。

## 临时文件

一次性脚本、调试样本、中间 PDF 与截图统一放 `scripts/tmp/`，任务结束前清理，不得散落在根目录、`doc/` 或 `src/`。
