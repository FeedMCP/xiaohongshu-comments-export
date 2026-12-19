# xiaohongshu-comments-export — 小红书评论与楼中楼一键导出 Excel 工具（`.xlsx` / CSV）

**免登录小红书、免浏览器插件、免 Cookie / 滑块 / `xsec_token`，一行命令把小红书单篇或多篇笔记的一级评论与二级楼中楼回复一键导出到 Excel（`.xlsx`）和 CSV，并支持脱敏输出直接喂给 ChatGPT / Claude / DeepSeek 做用户痛点分析。**

> **🌐 不想装 Python？[点这里直接用免登录免费网页版导出小红书评论（CSV / Excel / 一键给 AI）→](https://feedmcp.com/zh/tools/xiaohongshu-comment-export/?utm_source=github-xhs-comments)** · **[Free browser tool (EN / RedNote)](https://feedmcp.com/tools/xiaohongshu-comment-export/?utm_source=github-xhs-comments)**
> 粘贴笔记链接即可免登录免费导出前 20 条评论（每网络每天 3 次，24h 缓存不计次）；需要全量评论、楼中楼回复或关键词批量搜爆文再用本 CLI 脚本。

> 底层接入 [FeedMCP](https://feedmcp.com/zh/?utm_source=github-xhs-comments) 公开数据 API · [获取 API Key（邮箱注册送 $0.10 试用额度，无需绑卡）](https://feedmcp.com/zh/console/keys/?utm_source=github-xhs-comments) · [小红书 22 个接口文档](https://feedmcp.com/zh/apis/xiaohongshu/?utm_source=github-xhs-comments)

---

## 核心特性

- **零第三方依赖，直接生成标准多工作表 Excel（`.xlsx`）**：仅需 Python 3.9+ 标准库，无需 `pip install openpyxl` 或 `pandas`，自动生成两个工作表：
  - `全部评论`：标注「一级评论 / 二级回复」、`parent_comment_id` 与父评论原文摘要、评论正文、点赞数、回复数、发布时间。
  - `笔记概览`：笔记标题、链接、作者、点赞/收藏/评论/分享数与实际导出条数。
- **支持楼中楼二级回复（`--with-replies`）**：自动跳过 `reply_count == 0` 的评论，绝不浪费一次接口调用，且保留与父评论的对应关系。
- **粘贴分享文案即用**：直接粘贴小红书 App 复制的 `xhslink.com` 分享整段文案、`xiaohongshu.com/explore/...` 链接、24 位笔记 ID，或用 `--urls-file notes.txt` 批量导入多篇笔记。
- **支持按关键词搜爆文再批量导评论（`search-export`）**：先按关键词搜点赞最高的笔记，再把多篇笔记的评论汇总进同一个 Excel。
- **AI 分析专用脱敏模式（`--for-ai`）**：自动去除评论者昵称与用户 ID，只保留平台、层级、笔记标题、链接、父评论上下文、点赞、时间和评论正文，直接上传给 AI 总结好评、槽点与购买顾虑。
- **费用透明可控**：支持 `--dry-run` 先算预算、失败调用与空列表不收费、`X-Max-Price` 单次限价与 `Idempotency-Key` 24 小时防重扣。

---

## 快速上手（30 秒导出第一份 Excel）

```bash
# 1. 下载脚本（零依赖，无需 pip install）
git clone https://github.com/FeedMCP/xiaohongshu-comments-export.git
cd xiaohongshu-comments-export

# 2. 设置 API Key（邮箱注册即送 $0.10 免费额度，可跑 5 页评论）
export FEEDMCP_API_KEY="fmk_live_your_api_key"

# 3. 先用 --dry-run 预估费用（不扣费）
python3 xhs_comments_export.py export \
  --url "https://www.xiaohongshu.com/explore/69edd938000000001b0222be" \
  --max-pages 10 --with-note --with-replies --dry-run

# 4. 导出单篇爆款笔记评论 + 二级楼中楼到 Excel (.xlsx) 和 CSV
python3 xhs_comments_export.py export \
  --url "https://www.xiaohongshu.com/explore/69edd938000000001b0222be" \
  --max-pages 10 --with-note --with-replies \
  --out ./xhs_comments.xlsx
```

### 更多高频场景命令

```bash
# 场景 A：批量导出多篇笔记评论到同一个 Excel（每行放一个链接或分享文案）
python3 xhs_comments_export.py export \
  --urls-file notes.txt --with-note --max-pages 5 --out ./batch_comments.xlsx

# 场景 B：按关键词搜点赞最高的 5 篇笔记，再批量把评论汇总成一个 Excel
python3 xhs_comments_export.py search-export \
  --keyword "敏感肌防晒" --search-sort likes --time week \
  --notes 5 --max-pages 3 --out ./sunscreen_feedback.xlsx

# 场景 C：导出脱敏版 CSV，直接拖进 ChatGPT / Claude / DeepSeek 问「大家都在吐槽什么」
python3 xhs_comments_export.py export \
  --url "https://www.xiaohongshu.com/explore/69edd938000000001b0222be" \
  --max-pages 5 --for-ai --format csv --out ./for_ai.csv
```

---

## 费用参考

| 接口 | 用途 | 单价（USD） |
|---|---|---|
| `xiaohongshu.notes.comments.list` | 分页拉取一级评论（每页约 10–20 条） | $0.02 / 页 |
| `xiaohongshu.notes.comments.replies.list` | 拉取单条评论的楼中楼二级回复（仅对 `reply_count > 0` 调用） | $0.02 / 页 |
| `xiaohongshu.notes.get` | 拉取笔记标题、点赞/收藏/评论数（开启 `--with-note` 时） | $0.02 / 篇 |
| `xiaohongshu.notes.search` | 按关键词搜索笔记（`search-export` 子命令） | $0.04 / 页 |

- 邮箱注册送 **$0.10 试用额度**（无需绑卡），可直接免费拉取 **5 页评论（约 50–100 条）** 验证效果。
- 失败、超时、笔记不存在或空列表均**不扣费**；按次充值最低 $10（支持支付宝、银行卡、Apple Pay、Google Pay），没有月费，余额永不过期。

---

## 也可以直接在 AI 或 Python SDK 里调用

- **在 Claude / ChatGPT / Cursor / WorkBuddy 中免代码直接问**：接入 FeedMCP 远程 MCP（`https://api.feedmcp.com/mcp`，支持 OAuth 免 Key 登录），把笔记链接贴给 AI 即可自动翻页总结评论。
- **Python SDK（支持 21 个平台）**：`pip install feedmcp-sdk`（[FeedMCP/feedmcp-python](https://github.com/FeedMCP/feedmcp-python)）。
- **微信公众号历史文章批量导出**：[FeedMCP/wechat-article-export](https://github.com/FeedMCP/wechat-article-export)。

---

## 运行单元测试

```bash
python3 -m unittest discover -s tests -v
```

## License

MIT
