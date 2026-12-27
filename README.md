# 本机资源总览（SystemOverview）

读取 Windows SRU 资源库（SRUDB.dat），统计近期网络流量与磁盘写入，按应用汇总生成 HTML 报告。

数据来源由项目自带的 NirSoft 工具导出（免费软件，版权归 NirSoft 所有）：

- `tools/NetworkUsageView.exe` → 网络表（Network Data Usage）
- `tools/AppResourcesUsageView.exe` → 磁盘表（Application Resource Usage）

非管理员运行时会弹一次 UAC，在同一个提权子进程里连续导出两份 CSV，再合成页面。输出在 `.cache/` 下（已加入 `.gitignore`，含本机使用数据，不会提交）：

- `.cache/总览-Tab版.html`：网络 / 磁盘分页签切换
- `.cache/总览-融合版.html`：同屏上下分区 + 合并表

## 用法

```bash
python build_overview.py               # 重新导出并生成
python build_overview.py --no-refresh  # 复用现有 CSV（调试用）
python build_overview.py --no-open     # 生成后不打开浏览器
```
