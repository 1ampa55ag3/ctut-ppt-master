# 中文渲染排查

1. 对同一页同时检查 PDF 文字层和截图。若中文消失或变成方块，先核对所用电脑是否安装微软雅黑及粗体、LibreOffice 是否能访问用户字体目录。
2. 在 macOS 上检查 `~/Library/Fonts`、`/Library/Fonts` 与 `/System/Library/Fonts`。若 LibreOffice 的 fontconfig 报错，可在任务目录建立本次转换专用的 `fonts.conf`，把下面的用户字体路径替换成实际绝对路径。

```xml
<?xml version="1.0"?>
<fontconfig>
  <dir>/System/Library/Fonts</dir>
  <dir>/Library/Fonts</dir>
  <dir>/实际用户目录/Library/Fonts</dir>
  <cachedir prefix="xdg">fontconfig</cachedir>
</fontconfig>
```

3. 仅为生成和检查进程设置 `FONTCONFIG_FILE` 指向该文件。重新导出 PDF，使用 `pdftotext` 检查中文，使用 `pdftoppm` 看实际字形、行数和末行。对照页数，尤其检查页眉和新注入的文字。若仅部分对象缺失，查占位符继承、字号、文字颜色和母版层叠关系，并用 PowerPoint 交叉核对。
