# 国家标准清单采集导出工具

按附件同款 **17 列格式**，采集 **全国标准信息公共服务平台**（openstd.samr.gov.cn）
国家标准清单，并导出为 Excel。

## 一、能采什么

| 类别 | 参数 | 数据量（平台当前） |
|---|---|---|
| 推荐性国家标准 | `--category 2` | 约 63077 条 |
| 强制性国家标准 | `--category 1` | — |
| 指导性技术文件 | `--category 3` | — |

列表页直接给出：标准号、标准名称、状态、发布日期、实施日期；
详情页补全：中国标准分类号（CCS）、国际标准分类号（ICS）、归口部门、主管部门。

## 二、怎么用（Windows）

1. 确保电脑已安装 **Python 3.8 及以上**（安装时勾选 `Add Python to PATH`）。
2. 双击 **`run.bat`**。
3. 首次运行会自动安装依赖（需联网），随后开始采集。
4. 结束后，同目录下生成 **`推荐性国家标准清单.xlsx`**。

## 三、怎么用（macOS / Linux）

```bash
chmod +x run.sh
./run.sh
```

## 四、命令行参数

```bash
python openstd_collector.py --category 2          # 推荐性国家标准（默认）
python openstd_collector.py --category 1          # 强制性国家标准
python openstd_collector.py --category 3          # 指导性技术文件
python openstd_collector.py --threads 24          # 详情页并发线程（默认 16）
python openstd_collector.py --pages 5             # 只采前 5 页（快速试跑）
python openstd_collector.py --no-detail           # 不抓详情页（更快，缺 CCS/ICS/归口）
python openstd_collector.py --fresh               # 清空缓存，重新从头采集
python openstd_collector.py --out 我的清单.xlsx   # 指定输出文件名
```

## 五、断点续传

采集过程会把结果缓存到 `cache/` 目录：

- 中途关闭窗口、断网、程序报错，**再次运行会自动接着上次进度继续**，不会重头再来。
- 想彻底重来一遍，加 `--fresh` 参数，或直接删除 `cache/` 目录。

## 六、输出字段（17 列）

`标准号｜标准名称｜标准层级｜状态｜性质｜标准类别｜发布日期｜实施日期｜归口单位｜执行单位｜主管部门｜全部代替标准｜被代替标准｜中国标准分类号｜国际标准分类号｜来源｜详情链接`

> 其中「执行单位、全部代替标准、被代替标准」该平台列表页与详情页均不提供，按格式保留为空列。

## 七、耗时参考

全量约 6.3 万条，含详情页补全，普通家用网络约 **15～30 分钟**。
只抓列表（`--no-detail`）约 **10 分钟**。
