# BOM 物料差异对比网站

用于对比 BOM核对文件与 XP BOM 文件中的线材、端子、插件用量差异。

## 功能

- 支持标准 `.xlsx` 文件。
- 支持 WPS/Excel 导出的 HTML 表格形式 `.xlsx`。
- 线材按线种和线径汇总，例如 `0.35(FLRY-B)黄/黑` 汇总为 `FLRY-B_0.35`。
- BOM核对侧线材长度按 `*1000` 转换为 mm。
- 支持导出当前页面展示的 CSV 结果。

## 本地运行

```powershell
pip install -r requirements.txt
python server.py --host 127.0.0.1 --port 8765
```

浏览器打开：

```text
http://127.0.0.1:8765/
```

## 局域网共享

```powershell
python server.py --host 0.0.0.0 --port 8765
```

同一局域网用户访问：

```text
http://服务器IP:8765/
```
