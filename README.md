# dier-amazon-visual-assets

版本 **2026.11.28** · 发布日期 2026-11-28 · 入口 [SKILL.md](SKILL.md)

## 用途

从已登录的亚马逊视觉需求页面按 SKU 下载附件、归档需求表及共享盘同款同色原图。适合整批搬运、增量补搬和补漏。

## 在 Codex 中调用

将仓库中的 Skill 文件夹放入 Codex 的 skills 目录，确认入口为 `SKILL.md`。在新对话中复制下面的指令并替换占位内容。

```text
使用 $dier-amazon-visual-assets。从我已登录的「需求页面」读取 AIGC 待排期需求，补搬「月份或需求 ID」到「共享盘目标目录」，排除「需求 ID」。
```

## 输入与交付

提供已登录的目标页面和目标目录。详情需能取得完整 SKU、需求 ID、平铺图及来源路径。脚本从采集 JSON 读取附件。若已有本地原图，记录 `local_file`；使用网页原始地址则显式传 `--site-origin`，值来自当前获授权的 HTTPS 页面。

Windows、浏览器工具、Python 3.11+、Pillow、openpyxl；直接下载使用 curl。正背图写入 `上身` 与 `素材`，细节写入 `素材`，另外保存需求表和附件原图。

