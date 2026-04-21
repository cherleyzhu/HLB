# HLB Hire Purchase - Document Template Analysis

> HLB (Hong Leong Bank) 分期付款购车（Hire Purchase）业务文档模板分析资料，服务于 CrediOS 系统的文档生成功能。

---

## 一、总体概况

| 项目 | 数据 |
|------|------|
| 文档模板总数 | **86** 个 `.docx` + **87** 个 `.xml` 映射文件 |
| 模板技术方案 | Aspose.Words（通过 `.docx` 模板 + `.xml` 字段映射生成文档） |
| 历史遗留格式 | 早期使用 `.rtf` / `.doc` 模板（已迁移至 Aspose） |
| 文档大类 | 14 类（00-13 + 99） |
| 语言版本 | 英文（English）/ 马来文（Malay） |
| 产品类型 | Conventional（常规）/ Islamic（伊斯兰） |
| 签署方式 | 纸质 / E-Acceptance（电子签章）/ E-Acceptance Amendment（电子签章修订） |

---

## 二、文档生成方式

两种模式使用**同一套模板**：

1. **自动生成** — 系统在业务流程中自动触发生成（如标准版 LOU）
2. **手工生成** — Sales 通过 LOS 的 **Clause Generation** 菜单，指定 App Ref No. 并选择文件类型后提交生成
   - 部分文档（如 LOU Used With/Without Settlement 版本）仅支持手工触发

---

## 三、目录结构

```
Document Template Analysis/
│
├── 00_Application Form/          # 申请表
├── 01_HP Agreement/              # HP 协议（Part 1）
├── 02_HP Agreement Appendix/     # 协议附录
├── 03_HP Agreement for Guarantor/# 担保人协议
├── 04_HP Covering Letter/        # 附函
├── 05_HP Agreement Second Schedule/ # 协议第二附表
├── 06_HP T & C/                  # 条款与条件
├── 07_Appendix 3 & 4/            # 买方/卖方赔偿保证书
├── 08_Seller Related Letters/    # 卖方相关信函
├── 09_Letter of Undertaking & Conditional Approval/ # 承诺书及有条件批准
├── 10_Letter of Acknowledgement/ # 确认函
├── 11_Product Disclosure Sheet/  # 产品披露表
├── 12_E-Acceptance Print Log/    # 电子签章打印日志
├── 13_Rejection Letter/          # 拒绝信
├── 99_Others/                    # 其他模板
│
├── *.xlsx                        # 各类文档的映射分析表
├── 14_DOCS=LETTER_T.xls          # 文档-信函映射总表
├── About Document Generation.txt # 文档生成说明
├── Usage of documents.txt        # 文档用途说明
├── folder_structure.txt          # 目录结构记录
└── CrediOS Product Documentation Changes needed v1-Feb 2026.pptx  # 变更需求文档
```

---

## 四、各类文档详细说明

### 00 - Application Form（申请表）

| 编号 | 文档名称 | 语言 | 签署方式 |
|------|----------|------|----------|
| 415-47 | HP Application Form | English | 纸质 |
| 459-72 | HP Application Form (Malay) | Malay | 纸质 |
| 471-74 | HP Application Form (Malay) (E-Acceptance) | Malay | E-Acceptance |
| 472-73 | HP Application Form (English) (E-Acceptance) | English | E-Acceptance |
| 469-76 | HP Application Form (Malay) (E-Acceptance Amendment) | Malay | E-Acceptance Amendment |
| 470-75 | HP Application Form (English) (E-Acceptance Amendment) | English | E-Acceptance Amendment |

### 01 - HP Agreement（分期付款协议 - Part 1）

分三个子目录：

#### 001 - 常规版本（纸质签署）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 372-01 | Hire Purchase Agreement - Part 1 | Conventional | English |
| 379-02 | Hire Purchase Agreement - Part 1 | Conventional | Malay |
| 380-03 | Hire Purchase i-Agreement - Part 1 | Islamic | English |
| 373-04 | Hire Purchase i-Agreement - Part 1 | Islamic | Malay |

#### 002 - E-Acceptance 版本（电子签章）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 475-51 | HP Agreement (Conventional) - Part 1 | Conventional | English |
| 477-52 | HP Agreement (Conventional) - Part 1 | Conventional | Malay |
| 489-53 | HP i-Agreement (Islamic) - Part 1 | Islamic | English |
| 491-54 | HP i-Agreement (Islamic) - Part 1 | Islamic | Malay |

#### 003 - E-Acceptance Amendment 版本（电子签章修订）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 479-62 | HP Agreement (Conventional) - Part 1 | Conventional | English |
| 468-63 | HP Agreement (Conventional) - Part 1 | Conventional | Malay |
| 467-64 | HP i-Agreement (Islamic) - Part 1 | Islamic | English |
| 466-65 | HP i-Agreement (Islamic) - Part 1 | Islamic | Malay |

### 02 - HP Agreement Appendix（协议附录）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 374-05 | Appendix to Hire Purchase Agreement | Conventional | English |
| 381-06 | Appendix to Hire Purchase Agreement | Conventional | Malay |
| 375-07 | Appendix to Hire Purchase i-Agreement | Islamic | English |
| 376-08 | Appendix to Hire Purchase i-Agreement | Islamic | Malay |

### 03 - HP Agreement for Guarantor（担保人协议）

| 编号 | 文档名称 | 说明 |
|------|----------|------|
| 322-09 | Guarantee of Hire Purchase Agreement | 担保协议（Conventional） |
| 323-10 | Guarantee of Hire Purchase i-Agreement | 担保协议（Islamic） |
| 334-28 | Guarantor Right & Liabilities Waiver Form (FULL) | 担保人权利与责任豁免表 |

- `Samples/` — 包含实际生成文档的 PDF 样本
- `Discard/` — 包含历史版本的旧模板（已弃用）

### 04 - HP Covering Letter（附函）

| 编号 | 文档名称 | 收件人 |
|------|----------|--------|
| 383-11 | Covering Letter to Hirer | 承租人（Hirer） |
| 382-12 | Covering Letter to Guarantor | 担保人（Guarantor） |

### 05 - HP Agreement Second Schedule（协议第二附表）

| 编号 | 文档名称 | 签署方式 |
|------|----------|----------|
| 389-13 | Second Schedule PART I | 纸质 |
| 390-14 | Second Schedule PART II | 纸质 |
| 493-55 | Second Schedule PART I (E-Acceptance) | E-Acceptance |
| 465-66 | Second Schedule PART I (E-Acceptance Amendment) | E-Acceptance Amendment |

### 06 - HP T & C（条款与条件）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 384-15 | HP & IHP Terms & Conditions | Conventional | English |
| 385-16 | HP & IHP Terms & Conditions BM | Conventional | Malay |
| 391-17 | HP i-Terms & Conditions | Islamic | English |
| 386-18 | HP i-Terms & Conditions BM | Islamic | Malay |

### 07 - Appendix 3 & 4（买方/卖方赔偿保证书）

用于 **Used Car（二手车）** 场景：
- **Appendix 3** — 当卖方为个人时，卖方声明拥有该车辆的处置权利
- **Appendix 4** — 买方声明已核实车辆，并承诺维持车辆所有权稳定及按期还款

| 编号 | 文档名称 | 签署方式 |
|------|----------|----------|
| 387-19 | Appendix 3 - Dealer or Vendor Indemnity Letter | 纸质 |
| 392-20 | Appendix 4 - Customer or Hirer Indemnity Letter | 纸质 |
| 474-61 | Appendix 4 (E-Acceptance) | E-Acceptance |
| 473-71 | Appendix 4 (E-Acceptance Amendment) | E-Acceptance Amendment |

### 08 - Seller Related Letters（卖方相关信函）

| 编号 | 文档名称 | 用途 |
|------|----------|------|
| 393-21 | HP066(1) Delivery Receipt | 交货收据 |
| 394-22 | HP216 Seller Invoice (Direct) | 卖方发票（直销） |
| 395-23 | HP276(1) Dealer Indemnity Letter (FBTorUsed) | 经销商赔偿保证书（资金在转让前拨付） |
| 396-24 | HP546(2) Seller Authorization Letter for Settlement | 卖方授权书（结算用，发给原贷款行） |
| 397-25 | HP556(1) Seller Letter of Undertaking (for Settlement) | 卖方承诺书（结算用，发给新贷款行） |
| 398-26 | HP566(2) Dealer Indemnity Letter (FBR) | 经销商赔偿保证书（资金在注册前拨付） |

> **说明**：Used Car with settlement 目前仅支持原贷款为 HLB 自己发放的场景，因此 HP546 和 HP556 中涉及的金融机构主体都是 HLB。

### 09 - Letter of Undertaking & Conditional Approval（承诺书及有条件批准）

此类别按业务场景分为多个子目录：

#### HP_LOU — 标准 LOU（新车）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 427-41 | LOU Conventional (E) | Conventional | English |
| 429-42 | LOU Conventional | Conventional | Malay |
| 428-43 | LOU Islamic (E) | Islamic | English |
| 425-44 | LOU Islamic | Islamic | Malay |

#### HP_LOU_Used_ST — LOU Used Car With Settlement（二手车+结算）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 409-29 | LOU Used With Settlement Conventional (E) | Conventional | English |
| 410-30 | LOU Used With Settlement Conventional | Conventional | Malay |
| 411-31 | LOU Used With Settlement Islamic (E) | Islamic | English |
| 412-32 | LOU Used With Settlement Islamic | Islamic | Malay |

#### HP_LOU_Used_NO_ST — LOU Used Car Without Settlement（二手车+无结算）

| 编号 | 文档名称 | 产品类型 | 语言 |
|------|----------|----------|------|
| 413-33 | LOU Used Without Settlement Conventional (E) | Conventional | English |
| 414-34 | LOU Used Without Settlement Conventional | Conventional | Malay |
| 416-35 | LOU Used Without Settlement Islamic (E) | Islamic | English |
| 420-36 | LOU Used Without Settlement Islamic | Islamic | Malay |

#### 其他

| 编号 | 文档名称 | 用途 |
|------|----------|------|
| 423-38 | Cancellation Letter of Undertaking | LOU 取消函 |
| 424-39 | Conditional Approval Memo | 有条件批准备忘录 |

- `Clause in LOU/` — LOU 条款分析表（`.xlsx`），含 Conventional/Islamic × E-Acceptance 的条款对比
- `Clause Setup/` — 条款配置相关资料

> **注意**：LOU Used With/Without Settlement 版本为 Sales 手工触发生成，系统只会自动生成默认的标准版本。

### 10 - Letter of Acknowledgement（确认函）

| 编号 | 文档名称 | 用途 |
|------|----------|------|
| 399-27 | HP576 Letter of Acknowledgement by Hirer (FBR) | 承租人确认分期开始（资金在注册前拨付） |
| 417-37 | Dealer LOA | 经销商授权函 |

### 11 - Product Disclosure Sheet（产品披露表）

分三个子目录：

| 子目录 | 说明 |
|--------|------|
| 001_PDS | 常规纸质版本（4 种：Conventional/Islamic × English/Malay） |
| 002_PDS - EACC | E-Acceptance 版本（4 种） |
| 003_PDS - EACC Amend | E-Acceptance Amendment 版本（4 种） |

### 12 - E-Acceptance Print Log（电子签章打印日志）

| 编号 | 文档名称 |
|------|----------|
| 460 | E-Acceptance Print Log |

### 13 - Rejection Letter（拒绝信）

| 编号 | 文档名称 |
|------|----------|
| 426-40 | HP Rejection Letter |

### 99 - Others（其他模板）

| 子目录 | 文档名称 | 说明 |
|--------|----------|------|
| BioMetricAsp | Biometric Template | 生物识别模板 |
| CRAReportAsp | CRA Report | 征信报告（公司客户 IsPriCorp=Y 需打印担保人信息含 owner） |
| CreditTemplateHpAsp | Credit Template | 信贷模板 |
| Credit Approval Template (XLS) | Credit Approval | 信贷审批表（Excel 格式） |
| DisbSlipAsp | Disbursement Slip | 放款单据 |
| EHakmilikAsp | e-Hakmilik Template | 电子产权模板 |
| HpEconsentLetterAsp | e-Consent Letter | 电子同意书 |
| HpEconsentLogAsp | e-Consent Print Log | 电子同意打印日志 |
| PricingTemplateHpAsp | Pricing Template | 定价模板 |
| Pricing Approval Template (XLS) | Pricing Approval | 定价审批表（Excel 格式） |

---

## 五、文件命名规则

每个模板文件夹的命名格式为：

```
{编号}-{序号} {文档名称} - Aspose
```

其中：
- **编号**：系统中的文档 ID（如 372、475 等）
- **序号**：文档在该类别中的序号（如 01、02 等）
- **Aspose**：标识使用 Aspose 技术生成

文件夹内包含：
- `.docx` — Word 模板文件（含日期后缀，如 `_20220920`）
- `.xml` — 字段映射文件（含日期后缀）

---

## 六、业务术语说明

| 术语 | 说明 |
|------|------|
| **HP** | Hire Purchase，分期付款购车（Conventional 常规） |
| **IHP / i-Agreement** | Islamic Hire Purchase，伊斯兰分期付款购车 |
| **Hirer** | 承租人（购车客户） |
| **Guarantor** | 担保人 |
| **Dealer / Vendor / Seller** | 经销商 / 供应商 / 卖方 |
| **LOU** | Letter of Undertaking，承诺书 |
| **E-Acceptance (EACC)** | 电子签章 |
| **E-Acceptance Amendment** | 电子签章修订（修改已签署的电子合同） |
| **FBR** | Funding Before Registration，注册前拨付 |
| **FBTorUsed** | Funding Before Transfer (or Used)，转让前拨付（二手车） |
| **Settlement** | 结算（用于二手车已有贷款的场景） |
| **PDS** | Product Disclosure Sheet，产品披露表 |
| **VehicleType P** | Pre-registration，经销商样品车（已注册，属于二手车子类） |
| **CRA** | Credit Reference Agency，征信机构 |

---

## 七、辅助文件说明

| 文件 | 用途 |
|------|------|
| `About Document Generation.txt` | 文档生成方式的说明及业务场景备注 |
| `Usage of documents.txt` | Appendix 3/4 在二手车场景的用途说明 |
| `folder_structure.txt` | 完整目录结构导出 |
| `tree cmd.txt` | 生成目录结构的 tree 命令记录 |
| `14_DOCS=LETTER_T.xls` | 文档与信函的映射总表 |
| `*.xlsx`（各类别根目录） | 对应类别的文档字段映射分析表 |
| `CrediOS Product Documentation Changes needed v1-Feb 2026.pptx` | 2026年2月文档变更需求 |
