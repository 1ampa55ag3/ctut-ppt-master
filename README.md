# 无人科技 PPT 大师

把会议纪要、工作总结、报表和照片整理成可编辑的 PowerPoint 汇报。技能提供两套中国电信风格的母版，可以在同一页组合图表、表格、图片和分点说明，生成后检查文字溢出、版式偏移和部分数据口径问题。

## 在 TeleAgent 中安装

[下载 TeleAgent 轻量包](https://github.com/1ampa55ag3/ctut-ppt-master/releases/download/v3.2.0/ctut-ppt-master-3.2.0-TeleAgent.zip)

如果上传文件不能超过 1 MB，请上传上面的 ZIP。轻量包保留生成脚本、版式映射和参考资料，两份较大的 PowerPoint 模板留在 GitHub。首次使用时，Agent 会把缺少的模板下载到技能的 `templates/` 目录。只要该目录保留，后续生成就能离线读取模板。

安装后，可以直接把下面这段发给 Agent。

> 请初始化无人科技 PPT 大师（ctut-ppt-master）。找到包含 SKILL.md 的技能根目录，检查 Python 3.9+ 和 requirements.txt 中的依赖。在该目录运行 `python3 scripts/init_templates.py`，确认 A、B 两份模板及映射都通过校验。告诉我模板保存在哪个目录。如果初始化失败，请报告原因，保留已有文件。

直接要求制作 PPT 也可以。`scripts/deliver.py` 会在生成前执行相同的模板检查。下载失败时可以重试，不占用稿件修订次数。

## 模板位置

| 母版 | 相对于 SKILL.md 的保存路径 | 文件大小 |
| --- | --- | ---: |
| [A · 左红签版](https://raw.githubusercontent.com/1ampa55ag3/ctut-ppt-master/v3.2.0/templates/A-左红签版.potx) | `templates/A-左红签版.potx` | 1,037,856 字节 |
| [B · 右上 5G 版](https://raw.githubusercontent.com/1ampa55ag3/ctut-ppt-master/v3.2.0/templates/B-右上5G版.potx) | `templates/B-右上5G版.potx` | 2,169,334 字节 |

初始化脚本只使用 Python 标准库。它先访问 `raw.githubusercontent.com`，连接失败时改用 `api.github.com`。模板来自固定版本 `v3.2.0`，无需登录 GitHub。脚本按 [SHA-256 校验值](scripts/template_names.py) 检查模板和映射，不会上传大纲、报表或图片。

- **环境不能访问 GitHub**。从可联网的设备下载表中的两份文件，按原名放到指定目录，再运行初始化命令。也可以直接使用[包含两套模板的完整源码包](https://github.com/1ampa55ag3/ctut-ppt-master/archive/refs/tags/v3.2.0.zip)。
- **技能目录只读**。把整个技能复制到可写的持久目录，在副本中初始化并运行。若每次任务都会重置目录，需重新下载或使用完整版。
- **校验未通过**。脚本会保留已有文件。先将冲突的模板备份到其他目录，再运行初始化命令。若报错指向映射文件，请从同一版本恢复对应的 JSON。

## 本地使用

完整仓库已含两份模板。进入技能根目录，在 Python 3.9 或更高版本的环境中执行以下命令。

```bash
python3 -m pip install -r requirements.txt
python3 scripts/init_templates.py
```

将素材交给 Agent，说明听众、页数和希望采用的母版。

> 用 A 版做一份 10 页的上半年经营分析，给部门负责人汇报。按附件里的目标和实际完成值计算差距，列出下半年优先处理的三件事。图表保留为可编辑格式。

已有 [符合技能规范的大纲](SKILL.md) 时，可直接运行下面的命令。请把输入和输出路径换成技能目录以外的实际路径。使用 B 版时将 `--template A` 改为 `--template B`。

```bash
python3 scripts/deliver.py --template A --outline /path/to/outline.json --job /path/to/report
```

成稿路径以命令输出为准。预览需要 LibreOffice 和相应字体，缺少预览环境时仍可生成 PPTX 并执行静态检查。交付前请核对图表数据和实际放映效果。
