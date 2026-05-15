# Repeater CSV Exporter v9 General

通用版 Repeater 导出插件。

## v9 目标

v8 可以满足特定 Repeater 分组结构，但不够通用。v9 改成通用逻辑：

1. 只扫描 Burp 的 Repeater / 重放器。
2. 不依赖中文菜单名。
3. 不依赖固定分组顺序。
4. 每个主 Repeater 标签页都会先切换进去读取请求。
5. 有 HTTP Request 就导出。
6. 没有 HTTP Request 的标签，才根据开关决定是否作为分组。
7. 未分组名称可自定义。
8. Burp 标签刷新等待时间可调整，适配不同电脑/不同 Burp 版本。

## Excel 字段

只保留：

```text
index
first_menu
trigger_path
url
host
path
status_code
response_line
request_raw
response_raw
request_truncated
response_truncated
```

## 通用设置

插件界面新增：

```text
启用智能分组
```

开启后：没有请求的标签会作为后续请求的 first_menu。

关闭后：所有请求都归到未分组名称，适合普通 Repeater 没有业务分组的情况。

```text
未分组名称
```

默认是 `未分组`，可以改成空、Default、No Group 等。

```text
标签刷新等待(ms)
```

默认 320ms。若漏扫，可以调大到 500、800、1000。

## 编译

```powershell
cd repeater-csv-exporter-v9-general
gradle clean jar
```

生成：

```text
build\libs\repeater-csv-exporter-v9-general-all-9.0.0.jar
```

Burp 加载这个 all jar。
