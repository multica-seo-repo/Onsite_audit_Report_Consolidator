# Onsite Report Consolidator

独立 Codex Skill，把明确指定的一次 onsite 审计 Excel 输出填入原 Checklist 模板，保留每个子项结果、Findings、Instruction、详情和导航。排除 GSC 第 7 系列；不负责审计、Drive 凭据、下载或上传。

输出主表名为 `(auto) SEO Checklist`。人工复核显示为 `Double check` 并列入下拉选项；未检查使用 `-`。主表重命名会同步更新引用及返回链接，G 列以实际工作表名链接至明细或表头，覆盖未检查项和第 7、8 部分。

详情表只填原模板已有 schema，不新增 Source 栏位或底部汇总块。额外字段及来源追踪保存在 `.validation.json`。主表链接跳到对应明细起始位置，没有明细时跳到表头；详情表顶部返回对应主表主题行。每次重建这些导航链接并验证准确目标。

## 使用

同一套 Skill 支持 Windows / macOS，使用 Python 3.10+、openpyxl 和 Pillow。先在仓库外的 venv 安装 `requirements.txt`；Pillow 用于保留模板截图，缺少时会明确停止。两边完整的安装命令见 [跨平台使用说明](references/platforms.md)。不需要本机安装 Excel 或连接 Google。

```text
python -m pip install -r requirements.txt
python scripts/consolidate.py doctor
python scripts/consolidate.py inspect "本次指定的 ZIP 或 run folder"
python scripts/consolidate.py extract "本次指定的.zip" --destination "新的本地工作目录"
python scripts/consolidate.py build --manifest "本次 run folder/run.json"
python scripts/consolidate.py verify "本次 run folder/Autocheck_onsite_audit_Company_2026-10-15.xlsx"
```

在 Codex 中安装时，将本仓库内容放入个人 skills 目录下的 `onsite-report-consolidator/`，然后新会话使用 `$onsite-report-consolidator`。开发仓库本身不等于全局安装。详细输入和可扩展映射见 [mapping.md](references/mapping.md)，执行约束见 [SKILL.md](SKILL.md)。

最终文件 `Autocheck_onsite_audit_{companyname}_{date}.xlsx` 与本次源报告放在同一 run folder，另附 `.validation.json` 校验记录。同名停止，不覆盖。ZIP、源报告和原模板保持不变。旧文件名需要逐文件明确启用兼容模式。

Registered topics cover HTTPS, robots.txt, sitemap, robots meta tags 12.1–12.3, pagination, hreflang and content checks 17.1–20.2. Robots meta tags supports its Checklist-only non-failure contract and validated failure evidence. Content supports registered combined and child split layouts. See references/mapping.md for exact schemas, preserved template limits and unsupported-input errors. Generated consolidation annotations are English; original source evidence remains unchanged.

## 校验

```text
python -m unittest discover -s tests -v
```

测试及真实样本使用本地文件，不需要服务账号。新增测试覆盖中文／空格路径、Mac 文件名 Unicode 规范化、相对路径分隔符、独立解释器和截图保留。GitHub Actions 配置了 Windows／macOS × Python 3.10／3.12 的同一测试集；是否通过以实际运行结果为准。

样本中的客户数据、生成报告和 run manifest 不提交到仓库。模板原有 Summary 断引用、Google 导出公式和 heading/gid 链接会保留并单独记录，不能宣称整个工作簿无错误；原生 Excel 的重算／点击行为需另行验证。

## Large image delivery

See [image evidence contract](references/image-evidence.md). Compact previews retain complete verified evidence in independently readable ZIP attachments.

## Technical report consolidation (26–28)

Use the exact relative source file `26-28 {company}_technical_audit_{YYYY-MM-DD}.xlsx`, topic `technical_audit`, and the source audit date in the consolidation manifest. Use the same company string as site.name. For a partial source supply its exact list of stable keys in sources[].checks. The range denotes the module family. The workbook carries check_key in Checklist and details; older files are recognized by original Item No. plus the exact English check name. Report mismatches without guessing. Keep findings.json, manifest.json and run-status.json in the source run directory. Only explicitly listed workbooks enter consolidation.

Both 27.1 findings share one destination row with their separate source narratives and statuses. A lone 27.1 component is partial. Preserve observations, all three manual checks and local Lighthouse labelling. Template 27.4 is not independently checked; 28.3 documents the local Lighthouse substitution. Series 7 remains excluded. Preserve source rows and unmapped evidence fields in the validation JSON.
