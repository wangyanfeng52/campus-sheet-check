# 高校 Excel 报表校验器

学院集中收表时，可以把同一模板的工作簿一次选进来。校验器指出哪一份表、哪个单元格需要修改，以及触发了哪条填写规则。基础版可免费在本机使用。

## 第一次使用

1. 在本仓库点 **Code → Download ZIP**，解压后用 Chrome 或 Edge 打开根目录的 **index.html**。这个网页也可以单独复制到另一台电脑使用。
2. 点 **运行虚构样例**。也可以点 **下载样例表**，用 Excel 打开，逐格核对下表。样例有 10 条虚构成果，表头在第 5 行。
3. 核对自己的材料时，在 **查看或更换规则** 中确认工作表名、列名和填写要求。选择或拖入同一规则包适用的多份 `.xlsx`。结果可以按文件和状态筛选，点 **导出 CSV** 保存整批明细，供逐项退回修改。

| 工作表 | 单元格 | 样例中的问题 |
| --- | --- | --- |
| 成果自评 | D8 | 自评分填了 105，超出 0 至 100 的允许范围。 |
| 成果自评 | F12 | 加权分被写成固定数字 42。它恰好等于 84 × 50%，以后调整自评分时却不会更新。 |
| 成果自评 | G15 | 已填写成果名称，佐证编号留空。 |

可以在样例副本中把 B7 改为与 B6 相同的编号，再次校验会同时标出这两个位置。 [虚构样例工作簿](examples/yucai-demo.xlsx)

![离线网页列出虚构样例的三处问题](docs/demo.png)

## 检查范围

| 检查 | 判定方式 |
| --- | --- |
| 必填项 | 可设为每条记录必填，也可设为另一字段有内容时必填。空格按空值处理，数值 0 是有效输入。 |
| 重复项 | 在当前文件的目标工作表内按指定字段查重，标出同组各行。编号去掉首尾空格，保留文本前导零，区分大小写。 |
| 数值范围 | 检查 Excel 原始数值，区间包含上下限。看起来像数字的文本会提示修改，百分比 50% 的底层数值为 0.5。 |
| 公式被覆盖 | 检查指定列的单元格是否保留 Excel 公式。空白、固定数和写成文本的公式都会标出。公式表达式是否写对，需对照模板复核。 |

佐证检查只看规则指定的栏位是否填有内容。附件是否存在、能否打开、能否支持该成果，需另行核实。每个规则包处理一张指定的可见工作表，查重范围限于该表。需要填原始值的栏位出现公式时，报告会提示核对。

单批上限 50 份，每份不超过 8 MiB。目标表约 2 万行、20 万个单元格为处理上限。缺少目标工作表、表头缺失或重复、空模板、超过处理上限及无法读取的文件均标为“未完成校验”。同批其余文件继续处理。CSV 同时保留通过、需修改和未完成的文件；页面筛选只影响屏幕显示。

## 换用自己的规则

复制内置 JSON，按本单位模板修改 `sheet`、`headerRow` 和列名，再在网页上导入。字段按表头文字匹配，列的位置可调整。`recordFields` 列出识别一条记录的输入栏，任一栏有内容就检查该行。不要把预填权重或预铺公式列列入这些字段，否则空模板行也会被当作记录。 [内置规则包](rules/yucai-demo.json)

下面的规则适用于一张名为“成果登记”、第 1 行为表头的表。成果名称有内容时必须填写佐证编号。

```json
{
  "version": 1,
  "name": "成果登记",
  "sheet": "成果登记",
  "headerRow": 1,
  "recordFields": ["成果名称", "佐证编号"],
  "rules": [
    {"type": "required", "field": "成果名称"},
    {"type": "required", "field": "佐证编号", "whenPresent": "成果名称"}
  ]
}
```

## 本机 API

网页本身无需安装软件。脚本用户在装有 Node.js 20 或更高版本的电脑上，进入解压目录，运行以下命令。发布包已包含执行所需的代码。

```sh
node api/server.cjs
```

服务只监听 `127.0.0.1:8765`。可用 `--port 8877` 改端口，或用 `--rules path/to/rules.json` 指定 API 使用的规则包。网页可独立导入规则。终端按 Ctrl+C 停止服务。

| 接口 | 作用 |
| --- | --- |
| `GET /v1/health` | 检查服务状态和版本。 |
| `GET /v1/rules` | 查看当前 API 使用的规则包。 |
| `POST /v1/check?name=demo.xlsx` | 以 `application/octet-stream` 发送一份工作簿的原始字节。返回状态、记录数和逐格问题。校验通过或查出问题时均返回 200，文件无法校验时返回 422。 |
| `POST /v1/batch` | 以 `application/json` 发送 `files` 数组，每项含 `name` 和文件内容的 `base64`。返回整批统计及各文件结果。请求体上限 48 MiB，更大的批次可分次提交。 |

在 Windows PowerShell 中测试单份样例。macOS 或 Linux 可用 `curl` 替换 `curl.exe`。

```powershell
curl.exe -sS -H "Content-Type: application/octet-stream" --data-binary "@examples/yucai-demo.xlsx" "http://127.0.0.1:8765/v1/check?name=demo.xlsx"
```

批量调用示例使用 Python 标准库。在项目根目录运行，修改 `paths` 即可更换输入。

```python
import base64
import json
from pathlib import Path
from urllib.request import Request, urlopen

paths = [Path("examples/yucai-demo.xlsx")]
files = [{"name": p.name, "base64": base64.b64encode(p.read_bytes()).decode("ascii")} for p in paths]
request = Request(
    "http://127.0.0.1:8765/v1/batch",
    data=json.dumps({"files": files}).encode(),
    headers={"Content-Type": "application/json"},
)
with urlopen(request) as response:
    print(json.dumps(json.load(response), ensure_ascii=False, indent=2))
```

## 数据处理与复核

选择的表格只在本机内存中读取。网页无登录、外部资源请求或使用日志；关闭页面即释放本次结果。只有主动导出的报告会写入下载目录。API 不记录请求体，也不执行公式、宏或外部链接。报告可能包含所选文件名和触发规则的填报值，请按原材料的方式保存。

仓库中的工作簿从空白文件生成，示例编号均为虚构。不得将真实填报材料附在公开反馈中。第三方组件的授权文本随包提供。 [第三方声明](THIRD_PARTY_NOTICES.txt)

开发者可从同一套源码重新构建离线网页和 API。依赖版本记录在 `package-lock.json` 中。首次安装构建依赖需要联网，使用已生成的网页和 API 可以断网。

```sh
npm ci
npm run build
npm test
```

回归测试覆盖样例定位、同表查重、条件必填、区间端点、列顺序变化、模板不匹配、CSV 导出和批量请求。20 份虚构输入的批量测试由 10 份各含 3 处问题的表、8 份合格表和 2 份无法读取的文件组成，期望报告 30 处问题。
