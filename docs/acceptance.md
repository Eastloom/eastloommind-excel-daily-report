# Excel经营日报示例验收与人工复核

版本 `0.1.0`；资料日期2026-12-03。验收先核对同一输入是否得到约定结果，再检查异常能否阻断确认、人工责任是否留痕。这个示例的技术验收不能替代真实项目的合同验收。

## 复现正常与异常结果

在仓库根目录执行：

```bash
python3 -m eastloom_report generate --input data/orders_clean.xlsx --date 2026-12-02 --output-dir reports/clean
python3 -m eastloom_report generate --input data/orders_anomalies.xlsx --date 2026-12-02 --output-dir reports/anomalies
```

第一条返回 `0`，第二条返回 `2`。每次应输出 `summary.json`、`report.html`、`report.md`、`issues.csv`、`review.json`。分别检查命令的返回值，不要以最后一条命令的状态推定全部命令成功。

| 检查项 | 正常样例的预期 | 异常样例的预期 |
| --- | --- | --- |
| 统计 | 完成5单；销售4600.49，成本3060.24，毛利1540.25 | 完成4单；销售3400.49，成本2360.24，毛利1040.25 |
| 异常行 | 0 | 8；重复 `D001` 两行均排除 |
| 结果说明 | 数据校验通过，待人工复核 | 校验通过行小计，非完整经营结果 |
| 原始Excel | 保持不变 | 保持不变 |
| 默认复核 | `pending` | `pending`，且异常不得通过复核 |

同时核对渠道拆分、日期及取消记录，见[数据契约](data-contract.md)。检查HTML与Markdown中的数字是否与JSON一致；检查异常清单能否定位到原Excel行。

## 待填复核表必须被阻断

刚生成的 `review.json` 不表示任何人已确认。执行：

```bash
python3 -m eastloom_report check-review --input data/orders_clean.xlsx --report-dir reports/clean
```

默认复核表未填，命令应返回 `1`，不能产出本次通过的 `review-record.json`。样例保留待填状态，不能为了演示而伪造审核人或预先写成批准。

## 实际复核人要确认什么

按生成的 `review.json` 结构填写，不删除或改写其版本绑定字段。

| 复核内容 | 填写或核对要求 |
| --- | --- |
| `checks.source` | 实际核对来源文件、目标日期、字段与本次输入版本 |
| `checks.rules` | 实际核对纳入条件、去重、金额和毛利规则 |
| `checks.exceptions` | 实际核对异常清单及处理情况；有异常不能批准 |
| `reviewer` | 实际复核人的非空标识，不使用示例人名冒充 |
| `decision` | `pending`、`approve` 或 `reject`；通过要求为 `approve` |
| `note` | 补充核对依据、决定或退回处理说明 |
| `source_sha256`、`summary_sha256` | 保留生成的绑定值，分别核对输入SHA256及 `summary.json` 哈希 |

下面仅展示可填写字段的位置，保留待填值，不是一份已经批准的文件。请在程序生成的完整 `review.json` 中只修改这些字段，保留其余字段以及输入、统计哈希，不要用这个片段替换整个文件：

```json
{
  "reviewer": "",
  "decision": "pending",
  "checks": {
    "source": false,
    "rules": false,
    "exceptions": false
  },
  "note": ""
}
```

实际完成对应核对后再将三个布尔值改为 `true`，填写实际复核人和备注，按真实决定选择 `approve` 或 `reject`。没有完成核对时保持 `pending`。

三项核对必须全部确认、审核人非空、决定为 `approve`，且数据零异常。`check-review` 会重新读取输入、核对统计与文件绑定；全部条件满足后，才返回成功并生成 `review-record.json`。若改动输入或统计结果，应重新生成并重新核对，不能沿用旧批准记录。

复核表位于其他位置时，使用 `--review-file` 指定：

```bash
python3 -m eastloom_report check-review --input data/orders_clean.xlsx --report-dir reports/clean --review-file reports/clean/review.json
```

这个机制用于记录人工确认，审核人字段可以手工填写，不是真实身份认证、数字签名、不可篡改审计或权限管理。生产系统如需这些能力，应单独设计与验证。

## 地基法指导前期建设

东织AI的地基法是“口径、数据、权责”：

- 口径：目标日、完成状态、金额与毛利计算先约定，真实业务由谁确认口径也要明确。
- 数据：字段来自哪里、能否获授权取得、是否完整，先通过小样本校验。
- 权责：谁补缺失、谁处理异常、谁复核结果，在使用前约定。

本示例提供固定口径、合成输入与复核入口；不替真实企业完成授权或岗位安排。

## 验收三差距检查真实使用

验收三差距关注“数据、规则、责任”，应从范围约定时开始核对：

| 差距 | 真实业务需要补充的核对 | 本示例的证据及限制 |
| --- | --- | --- |
| 数据差距 | 真实字段、跨系统对账、缺失补齐与数据来源 | 正常及异常Excel可复现；合成数据不能证明真实接口可用 |
| 规则差距 | 退款、折扣、特批、成本归属等例外 | 固定校验与统计可读；真实例外需另行约定 |
| 责任差距 | 各岗位确认、异常处置、退回和最终决定 | 待填复核与哈希绑定可检查；未提供组织身份与权限系统 |

地基法指导怎么开始与建设，验收三差距检查能否进入实际使用，两者不合并为同一张三项清单。具体项目仍需业务方与实施团队共同确认范围、样本、验收条件和岗位责任。
