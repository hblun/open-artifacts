# 实验性 SharePoint HTML 运行时

这是独立兼容性实验，不替换现有 Data 编辑器、守护进程、MCP 或导出功能。作者使用 Python，将现有 Data 目录编译成一个 HTML 文件；读者无需安装 Open Artifacts。支持 CSV/JSON 快照、由 SharePoint 主机注入的 CSV/XLSX 数据、部分 `dash` API，以及主机提供的 D3。没有 D3 时显示原生数据表；缺少权限、数据错误或截断时不显示计算结果。

从仓库根目录运行：

```sh
python3 experiments/sharepoint/export.py test-artifacts/data/crossings \
  --trusted-author-code --include-snapshot-data --output /tmp/crossings.html
```

实时模式需要私有的绑定 JSON 文件，使用 `--bindings`，而不是 `--include-snapshot-data`。绑定必须是已验证的文件标识和文件名；XLSX 还需要准确的工作表名。禁止将真实绑定、机密数据或授权令牌提交到仓库。只编译经过审查的可信页面代码；脚本检查并不是安全沙箱。快照包含全部源数据。

在本目录运行 `python3 -m unittest -v test_export.py` 和 `node --test runtime.test.mjs`。可选浏览器测试需要 Playwright、Chromium 和本地 D3 v7.9.0（仅测试使用，不打包）。目前仍需要真实 SharePoint 租户验收。详细支持范围、约束和测试步骤见 [英文说明](README.md)。
