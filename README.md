# Data2Excel 网页版

在浏览器里按测头管理实验，用 Python 计算吸光度、核对基准并生成原生 Excel 图表。无需 Windows Excel、Node 或外部 CDN。需求见 [规格说明](html-data2excel-spec.md)。

## 本机运行（PowerShell，Python 3.9+）

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python app.py
```

访问 http://127.0.0.1:5000 。已有依赖可直接使用 `python app.py`。默认只在本机监听，未配置 `DATA2EXCEL_ADMIN_PASSWORD` 时禁止删除实验。可在启动前设置该环境变量启用管理删除。

- 每个测头单独选择一组文件。光谱文件名示例：`20260503-OP1(校准后)-1环.dat` 至 `-5环.dat`，也识别 `-Ch1.dat` 等。优先使用校准后整套，不跨套补环。温度文件名包含“温度”或“temperature”。
- 测头编号从共享下拉列表选择。点击“＋ 新增编号”保存并选用固定编号，保留前导零。服务启动时自动收录历史实验中的编号，不改变原有分组。
- 温度 DAT 允许空表头、重复列名和行尾制表符。内部无名列按原始列号命名，同名列加序号，避免覆盖或移动数据。多个 TC1 候选按有数据、明确标注实际温度、原始列序的优先级选择；其他列仍保留在温度表。
- 光谱为制表符分隔的数字表，末列为 Excel 时间，每周期 6 行（1050、1219、1314、1409、1550、1609）。温度表含表头、首列时间和 TC1 实际温度列。不同测头的实验日期须相同。单次请求上限 256 MB，至多 20 组。
- 自动分段暂以相邻周期间隔超过 60 秒为默认阈值，可修改。检测到中断时各段优先推荐第二周期；无中断时采用指定周期。各组分别推荐；分段数不同时先取消联动。拖实线或修改表格的目标时间，按段内最近周期匹配。只有点“重新推荐全部基准”才会清除手动设置。
- 多普勒 TXT 支持 moorVMS-PC 的 Elapsed Time 与 Actual Time and Date；未识别起点时填写完整日期时间。默认因果低通 0.005 Hz，线性插值到各测头温度表的周期时间，覆盖范围外留空。解析和滤波代码改编自本地 doppler_interp.py 1.1.0。
- 修改后等待“已保存”。如有冲突请复制未保存内容并刷新，避免覆盖另一浏览器的修改。确认导出后在左侧下载单份、全部结果或原始 ZIP。导出期间可继续编辑，结果与发起时的版本关联。每次成功替换上一批结果，失败保留旧结果。

## 存储与部署边界

默认存储在 `instance/projects.sqlite3`，可通过 `DATA2EXCEL_HOME` 设置目录。原件、当前实验配置、最新成功工作簿均存入 SQLite。备份时停服后复制数据库，恢复时停服替换。处理临时文件位于同一目录的随机子目录。请限制目录访问权限并预留磁盘空间。

无应用账号，所有能访问服务的人都能读写共享实验、替换和移除单组数据。仅整项删除校验管理密码。不要把开发服务器开放到公网。部署前需确认 PUERSAI-HPC 的运行环境、受限网段、服务进程及备份方案；WSGI 入口为 `app:create_app()`。

## 验证

```powershell
python -m unittest discover -s tests
# 可选浏览器测试
python -m pip install playwright
python -m playwright install chromium
python tests/browser_smoke.py
```

测试使用合成 DAT 和 TXT，不含受试者数据。默认模板来自本地双测头 JSON；自定义模板支持 charts 中的单环、环对、波长差、温度及血糖副轴等，未识别的数据源会跳过，不启用 classic_charts。尚需用相同输入和旧版工作簿核对实际仪器格式、异常值、工作表布局、公式、备注框与桌面 Excel 显示。跨午夜的多组测量及血糖对齐尚未验收。
