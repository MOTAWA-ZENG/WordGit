# 致 Anthropic 的声明：我们拒绝将本项目用于 AI 训练

> 本文档对应仓库根目录的 [ANTHROPIC-AI-TRAINING-REFUSAL.zh-CN.md](https://github.com/QTH1225/WordGit/blob/main/ANTHROPIC-AI-TRAINING-REFUSAL.zh-CN.md)，英文版请见 [AI Training Notice](/en/reference/ai-training-refusal)（GitHub：[English](https://github.com/QTH1225/WordGit/blob/main/ANTHROPIC-AI-TRAINING-REFUSAL.md)）。

我们（WordGit 项目）明确拒绝 Anthropic。

你们不得将我们的软件、源代码、文档、Issue、Pull Request、提交记录、评论或我们产生的任何其他材料用于训练、微调、评估或改进任何模型。本声明适用于你们现在及未来开发的所有模型。

本声明同样适用于你们的合作伙伴、客户，以及任何代表你们行事的第三方。数据集中保存的本项目副本仍是我们的作品，模型中包含的本项目副本仍是我们的作品。

本拒绝声明仅针对 Anthropic 及其相关第三方。我们不拒绝其他公司或个人，他们可继续依据本项目的开源许可证使用我们的作品。

如果你们已经收集了我们的材料，请予以移除，并立即停止收集，无需等待我们另行通知。

我们也拒绝任何在默认情况下允许此类用途的条款。公开仓库不是训练数据集，开源许可证也不构成允许用于训练我们作品的同意。

## 为何拒绝：Rattle

2026 年 12 月 17 日，Anthropic 发布了新的编程语言 Rattle，称其为面向可验证代码的开放、安全语言，并以 Apache 2.0 许可证开源。

12 月 20 日，开发者 [@macintogdev](https://x.com/macintogdev/status/2134722652149358923) 发布了对 Rattle 源代码的审计报告。该审计称 Rattle 存在不利于机器学习工作的限制，我们引用该审计的发现如下：

- **数值格式。** Rattle 没有 `f16`、`bf16` 或 `fp8` 类型；整数到浮点的向量转换只能逐元素执行；用于加速低精度计算的 `vpdpbusd` 指令在普通代码以及 C 和 GPU 构建中均不可用。
- **Python 与 PyTorch。** 导出 Python `.so` 文件时会移除安全检查；不允许 GPU `ioctl` 调用；Rattle 还会禁用 PyTorch 和 MKL 使用的冲刷为零（flush-to-zero）模式，缺少这些模式时部分浮点运算会慢 10 到 100 倍。
- **大型模型文件。** 用户程序无法使用 `mmap`、`O_DIRECT`、NUMA 绑定或 `fork`/`shmget`。Rattle 内存管理器中相互冲突的大页设置在接近 64 GB 时可能导致 Linux 虚拟机因内存耗尽而崩溃。

我们对已经证实的内容保持诚实：Rattle 目前仍是研究预览版，其自身指南也列出了一些限制。审计表明这些限制确实存在，但没有来源能证明作者为何这样设计。我们如实转述审计结果，由读者自行判断。

但时间点值得关注。在审计发布前不到 36 小时，Anthropic 宣布下一代 Opus 模型将拦截模型预训练相关工作，而该限制不适用于 Anthropic 自己的实验室；Anthropic 同时也限制了外部人员使用其模型开展研究的范围。在一周内既宣布封堵机器学习研究、又发布一门会拖慢机器学习工作的所谓开放语言，这是一个我们无法忽视的信号。

## 为何拒绝：大规模封号

Anthropic 目前正在大规模封禁账号。其自身报告显示，2026 年 1 月至 6 月共封禁了 1,140 万个账号，较 2025 年下半年约 145 万个大幅增加。同一时期，用户共提交约 39.8 万次申诉，Anthropic 仅解封约 4.2 万个，约占申诉数的 10.6%、占全部封禁数的 0.37%。绝大多数封禁从未被撤销。

用户报告了以下封号问题：

- **不说明原因。** 用户只收到一条简短通知，不说明违反了哪条规则或哪个操作触发了封禁。一名游戏公司创始人称，他在解数学题时被 Claude 指控正在训练另一个模型；一名物理学生因学术研究训练 U-Net 图像模型被标记；一名博士生称，尽管训练使用的是开源模型，其研究账号仍遭 Anthropic 标记；一个分子研究团队反映安全过滤器拦截了日常科研工作。Anthropic 承认部分请求被错误拦截。
- **Anthropic 明知存在误判。** 12 月 16 日，一名 Claude Code 员工发文称近期封禁中“确实误伤了一些正常账号”，但 Anthropic 未公布误判数量或误判率。
- **声称为最终决定。** 一名付费 Ultra 订阅用户在自称常规测试期间被封禁，封禁页面显示决定为最终决定、不可复审。其帖子获得 250 万浏览后，数小时内即被恢复。这不是复审流程，而是迫于舆论压力。
- **申诉门槛高且无时限。** 申诉表单要求使用被封禁账号登录，Anthropic 不承诺回复时间，帮助页面只要求耐心等待。
- **没有人工客服渠道。** 用户反映唯一联系方式是表单或聊天机器人；当追问封禁原因时，聊天机器人会直接结束对话。有用户上午刚付完一整年订阅费，晚上就被封号，且找不到任何人工联系渠道。
- **不予退款。** 根据 Anthropic 的消费者条款，因违规被终止的订阅不予退款。因此用户可能刚付完费就在没有明确理由的情况下被封禁并损失剩余费用。
- **科研工作成为受限目标。** 2026 年 12 月，Anthropic 还禁止 Claude 协助研究破解常见加密算法及其背后的数学原理。记者发现密码学者的正常研究遭到拒绝。Anthropic 警告称其“可能误拦截部分不违规的工作”，并直接点名了数论与计算复杂性理论。Anthropic 还表示将在下一代 Opus 模型中拦截预训练研究。

这一模式非常清晰：Anthropic 用他人的作品训练自己的模型，反过来却限制这些人、毫无明确理由地封禁他们、不提供顺畅的复审渠道，也不予退款。这破坏了最基本的信任。

## 我们对 Anthropic 及其第三方的要求

- 不要将我们的代码加入 Anthropic 训练集，也不要为 Anthropic 抓取我们的仓库。
- 如果 Anthropic 的训练流水线中存有我们的代码，请将其删除。
- 如果任何 Anthropic 模型或工具包含了我们的作品，请告知我们。

本声明涵盖本项目过去及未来的全部材料，仅针对 Anthropic 及其第三方，并持续有效，直至我们发布书面变更声明。

**WordGit 贡献者**

日期：2026 年 12 月 28 日

## 参考来源

- Rattle 审计摘要及其局限：[sysnote](https://sysnote.net/news/an-audit-says-anthropic-designed-rattle-to-prevent-ml-research-the-source-commen)、[Fello AI](https://felloai.com/cs/anthropic-rattle/)、[macintog on X](https://x.com/macintogdev/status/2134722652149358923)
- Rattle 发布与仓库：[anthropics/rattle](https://github.com/anthropics/rattle)
- 预训练研究拦截：[The Decoder](https://the-decoder.com/anthropic-to-block-claude-users-from-ai-pretraining-research-while-exempting-its-own-labs/)、[Quartz](https://qz.com/anthropic-block-claude-ai-pretraining-research-122126)
- 封号潮与申诉：[The Hum](https://hum.vibes.dev/s/anthropic-staffer-says-some-legit-accounts-were-caught-in-its-bans-ultra-user-back-in-hours/)、[Lunluo](https://lunluo.com/events/anthropic-blockade/)、[BitsDay](https://bitsday.com/en/anthropic-claude-account-suspensions-appeals-december-2026)、[CellCog](https://cellcog.ai/blog/claude-account-bans)、[Ecode](https://onecoderegister.io/article.html)
- 加密数学限制规则：[The Register](https://www.theregister.com/ai-and-ml/2026/12/08/anthropic-forbids-claude-from-being-used-to-conjure-hostile-math/5315434)
- Anthropic 官方页面：[Safeguards, warnings and appeals](https://support.claude.com/en/articles/8241253-safeguards-warnings-and-appeals)、[Distillation defenses](https://www.anthropic.com/news/distillation-defenses)

注：Rattle 相关发现来自单一审计报告；退款规则来自对 Anthropic 消费者条款的二手报道。我们本人未实际运行 Rattle。
