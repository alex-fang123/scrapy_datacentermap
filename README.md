# DataCenterMap Scraper

这个项目用于抓取 `https://www.datacentermap.com/datacenters/` 下的全部数据中心信息，并导出为 Excel。

当前脚本会提取：

- 数据中心名称
- 地址
- 功耗
- 建造年份
- `Ecosystem` 下的 `provider-connectivity` 扁平化记录
- 纬度、经度

输出文件默认包含 3 个 sheet：

- `flattened_rows`
  - 主输出
  - 一行代表一个 `provider-connectivity` 条目
- `datacenter_summary`
  - 一行代表一个数据中心
- `failures`
  - 抓取失败的 URL

## 文件

- `scrape_datacentermap.py`
  - 主抓取脚本
- `datacentermap_datacenters.xlsx`
  - 当前已生成的全量导出文件

## 运行环境

已验证环境：

- Python `3.12`
- `requests`
- `pandas`
- `openpyxl`
- `beautifulsoup4`

如果本机缺依赖，可安装：

```powershell
pip install requests pandas openpyxl beautifulsoup4
```

## 为什么需要代理

`datacentermap.com` 会对某些出口 IP 直接返回 `403`。  
如果直连打不开，脚本需要通过代理访问。

脚本支持：

- 不走代理
- `HTTP/HTTPS` 代理
- `SOCKS5` 代理（前提是本机 `requests` 环境已支持）

代理参数格式示例：

```text
http://username:password@host:port
```

## 最常用命令

### 1. 全量抓取

```powershell
python -u scrape_datacentermap.py `
  --output datacentermap_datacenters.xlsx `
  --state-dir .state_full_proxy `
  --workers 8 `
  --between-tabs-delay 0.02 `
  --progress-every 25 `
  --proxy http://username:password@host:port
```

说明：

- `-u`
  - 让 Python 立即刷新输出，实时看到进度
- `--workers 8`
  - 当前实测比较稳妥
- `--progress-every 25`
  - 每完成 25 个数据中心打印一行进度
- `--state-dir`
  - checkpoint 目录，支持断点续跑

### 2. 从断点继续

```powershell
python -u scrape_datacentermap.py `
  --output datacentermap_datacenters.xlsx `
  --state-dir .state_full_proxy `
  --workers 8 `
  --between-tabs-delay 0.02 `
  --progress-every 25 `
  --resume `
  --proxy http://username:password@host:port
```

### 3. 只抓一小部分做验证

```powershell
python -u scrape_datacentermap.py `
  --limit 20 `
  --output sample.xlsx `
  --state-dir .state_sample `
  --workers 8 `
  --between-tabs-delay 0.02 `
  --proxy http://username:password@host:port
```

### 4. 只根据 checkpoint 重建 Excel

如果抓取已经结束，或者中途中断但 checkpoint 已完整写入，可以直接重建工作簿：

```powershell
python -u scrape_datacentermap.py `
  --output datacentermap_datacenters.xlsx `
  --state-dir .state_full_proxy `
  --finalize-only
```

## 进度输出示例

脚本会输出类似这样的进度行：

```text
[6420/12934] 49.6% | summary_rows=6418 | flat_rows=113333 | failures=2 | rate=2.34 dc/s | eta=46m21s
```

含义：

- `6420/12934`
  - 已完成 / 总数
- `summary_rows`
  - 已写入 `datacenter_summary` 的数据中心数量
- `flat_rows`
  - 已写入 `flattened_rows` 的扁平化记录数量
- `failures`
  - 当前失败条数
- `rate`
  - 当前抓取速率
- `eta`
  - 预计剩余时间

## 输出字段说明

### `flattened_rows`

常用字段：

- `name`
- `operator`
- `address`
- `power`
- `build_year`
- `provider`
- `connectivity`
- `connectivity_category`
- `connectivity_code`
- `latitude`
- `longitude`
- `source_url`

这个 sheet 适合直接分析 `Ecosystem`。

### `datacenter_summary`

一个数据中心只保留一行，适合看基础信息总表。

### `failures`

如果不为空，说明某些 URL 抓取失败。  
常见原因：

- 代理不稳定
- 目标站点临时封禁
- 个别 URL 编码异常

## 常用参数

- `--output`
  - 输出 Excel 路径
- `--limit`
  - 只抓前 N 个
- `--offset`
  - 跳过前 N 个
- `--workers`
  - 并发线程数
- `--timeout`
  - HTTP 超时秒数
- `--retries`
  - 单次请求重试次数
- `--retry-backoff`
  - 重试基础退避时间
- `--between-tabs-delay`
  - `overview` 和 `ecosystem` 两次请求之间的间隔
- `--proxy`
  - 代理地址
- `--progress-every`
  - 每隔多少个数据中心打印一次进度
- `--state-dir`
  - checkpoint 目录
- `--resume`
  - 从 checkpoint 继续
- `--finalize-only`
  - 不再抓取，只重建 Excel

## 实际建议

- 目标站点如果已经开始返回 `403`，先换代理，不要盲目调高线程
- 线程数不是越高越好，当前项目实测 `8` 通常比 `12` 更稳
- 长时间全量抓取时，始终带上 `--state-dir` 和 `--resume`
- 如果只是测试代理是否可用，先跑 `--limit 20`

## 当前结果

当前目录下的 `datacentermap_datacenters.xlsx` 是已经完成的一份全量导出。  
如果需要重新抓取，建议保留旧文件，另存新的输出名。
