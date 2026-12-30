# Microsoft Word for Mac（Office.js 任务窗格）

本仓库（[MOTAWA-ZENG/WordGit](https://github.com/MOTAWA-ZENG/WordGit)）在上游 [QTH1225/WordGit](https://github.com/QTH1225/WordGit) 的基础上，为 **macOS 上的 Microsoft Word** 增加了一个 Office.js 任务窗格加载项（`addins/word-officejs/`）。上游的 WPS 文字加载项、COM 加载项与内核逻辑保持兼容，仍可照常使用。

> 本分支遵循上游 GPL-3.0 许可，未改动上游历史，所有 Word for Mac 适配均在后续提交中完成。

## 提供的能力

| 模块 | 功能 |
| --- | --- |
| 提交与历史 | 提交版本（提交前自动保存文档）、提交图、预览 / 导出 / 恢复任一历史版本（恢复前自动保存当前稿） |
| 分支 | 新建、切换、删除分支；切换后按提示关闭并重开文档 |
| 远程仓库 | 关联 / 修改远程仓库，获取、拉取（快进或提示合并）、推送；支持本地路径远程（`WORDGIT_ALLOW_LOCAL_REMOTES=1`） |
| 返稿审阅（M3） | 「导入返稿…」：选择审阅人返回的 `.docx`，用系统文件选择框上传到本地服务并归档原稿，再以「返稿为合并结果」写回当前稿；审阅人的修订（`w:ins`/`w:del`）与批注按原样保留，Word 显示修订标记 |
| 分支合并（M3） | 「合并分支…」：把其他分支合入当前分支，生成合并提交；快进或单边改动时直接合并，两边分叉后都有修改时按下方策略处理 |
| 文件身份恢复 | Word for Mac 保存文档时会重写文件（换 inode，可能补写 `w:rsidRoot`），内核的文件身份校验可能提示「此路径可能已换成另一份文档」。窗格会给出「仍是这份稿件，沿用原历史」按钮，一键重新绑定原历史后即可继续提交 |

### Word for Mac 的已知限制与处理方式

- **没有「比较文档」（Compare）接口**：Word for Mac 的 Office.js 不提供逐段比较并生成带修订合并稿的接口，因此：
  - 返稿合并（`merge/context` 的 `basisIsTarget` 路径）直接以**返稿整份内容**写回当前分支，并在新提交中保留与送审版本的父子关系；
  - 两边分叉后都有修改时，弹窗明确提示「以哪边为准」：
    - **采用分支内容**：整份使用来源分支，当前分支分叉后的改动不进入新版本（仍可在提交历史中找回）；
    - **保留当前内容**：不改文档，只把这次合并记入历史；
    - 需要逐段保留两边改动时：先「保留当前稿」合并，再「导出」来源版本为 `.docx`，把需要的段落复制进当前稿后提交。
- **写回后需重开文档**：合并 / 切换 / 恢复写回磁盘后，Word 中仍显示旧内容，需按横幅提示关闭文档（不保存）再重新打开。
- **功能区按钮**：`addins/word-officejs/manifest.xml` 已声明 `VersionOverrides`（开始选项卡「WordGit」组 →「WordGit 版本管理」按钮，点击打开任务窗格），并带正式图标（16/32/64/80 px）。若 Word 里仍是旧清单，请把安装步骤暂存的清单复制到 Word 的 `wef` 目录（见下）。

## 安装与启动

1. 启动本地服务（内核同时托管任务窗格静态资源 `http://localhost:<端口>/word-addin/`）：

   ```sh
   WORDGIT_ALLOW_LOCAL_REMOTES=1 WORDGIT_LANGUAGE=zh-CN ./wordgit serve --port 47821
   ```

   若希望使用本地路径作为远程仓库，加上 `WORDGIT_ALLOW_LOCAL_REMOTES=1`。

2. 安装加载项清单（把 `{{PORT}}` 替换为实际端口并写入 Word 的 `wef` 目录）：

   ```sh
   ./wordgit install --addin addins/word-officejs
   ```

   Word for Mac 的 `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` 受系统隐私保护，命令行可能无法直接写入。此时 `install` 会把渲染好的清单暂存到
   `~/Library/Application Support/WordGit/word-addin/WordGit.manifest.xml` 并在 Finder 中显示；请手动把它复制为
   `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/WordGit.manifest.xml`，然后重启 Word。

3. 在 Word 中打开 `.docx`：
   - 新版清单：**开始** 选项卡的 **WordGit** 组 → **WordGit 版本管理**；
   - 任意清单版本：**加载项** → 开发人员加载项 → **WordGit for Word**（或清单显示名 **WordGit**）。

## 打包

```sh
scripts/package-macos.sh WordGit/target/release/wordgit dist
```

产物 `WordGit-<版本>-macos-<arch>.tar.gz` 内包含 `addin-word-officejs/` 与 `Install-Word.command`（WPS 加载项仍为 `addin-wps/` 与 `Install.command`）。`Install-Word.command` 会调用 `wordgit install --addin addin-word-officejs` 并提示手动复制清单的路径。

## 验证状态

- 内核单元测试 + `wordgit` 二进制测试全部通过（含新增 `completed_merge_draft_does_not_block_binding_changes`）。
- HTTP / 界面模拟端到端（仓库外的 `e2e/`）：M2 接口 32 项、M3 接口 51 项、M2 界面 24 项、M3 界面 27 项，全部通过。
- 真机 Microsoft Word for Mac 16.x：提交、分支新建 / 切换、远程推送；导入返稿（系统文件选择框上传 → 归档 → 合并写回 → 修订标记保留）；两边都改时的选边弹窗（采用来源）→ 合并写回 → 关闭重开看到合并结果；Word 重写文件后的身份冲突恢复按钮。以上均实际走过并核对磁盘内容。
