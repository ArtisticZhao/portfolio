# Portfolio V2 · Apps Script

开发分支 portfolio-v2 对应独立的 Portfolio V2 绑定项目。V1 保持 master。由项目所有者在 GitHub 助手中将 V2 项目关联到此分支，只同步根目录 .gs 和 appsscript.json。不要给 V2 添加旧版每日更新触发器。

## 当前入口

重新打开 V2 后，使用 Portfolio V2 菜单的“检查表格结构及账户”。检查不写入数据。它检查目标 ID、16 个页签、12 张数据及配置表的列名顺序、非空账户行的唯一编号和 CashMode。账户为空时提示尚不可导入。本分支只有 V2 菜单。没有活动表格或绑定其他文件时不注册菜单。旧版更新及初始化入口仅在 master 维护。

## 行情接口

pv2History_(assets, start, end) 接收 Assets 表字段组成的对象列表，日期格式 yyyy-MM-dd。调用方负责筛选有效资产。CN 使用六位代码，HK 使用 HKG: 前缀，US 使用 Google Finance 代码。优先 PriceSymbol，其次 Symbol。银行理财、存款、现金和 STATEMENT 仅请求所需汇率。Google Finance 通过既有接口临时创建并回收辅助表。

返回 prices、fx（分别匹配 Prices、FX_Rates 的七列）和 missing（整个区间无有效观测的资产或币种）。只返回实际观测，不自动发布、不补零。新浪历史窗口受原接口 1023 条上限约束，长历史需分段及核对覆盖度。单日缺口、账单和估值时效由后续估值层处理。

## 本地验证

在仓库根目录运行 node tests/portfolioV2.cjs。测试模拟外部接口，无须授权。尚未执行 Google 端部署、在线行情验证、交割单导入和账务发布。

## 交易和持仓试算

同步本分支全部根目录 gs 文件（包括 ledgerV2.gs）后刷新表格。菜单“运行离线自检”使用内存样例，无需配置账户。“试算交易与持仓（只读）”读取四张 V2 表，仅弹窗展示前 15 项持仓，不发布数据。

- Accounts 按资金账户设置唯一文本 AccountID 和 CashMode。EXCLUDED 排除日常银行卡余额。TRACKED 必须从完整期初入金开始，不支持透支。
- Assets 至少提供唯一 AssetID 和 Currency。Transactions 使用相同编号，不依据币种猜测账户。
- 每笔交易提供唯一 TransactionID、TradeDate、AccountID、AssetID、Type、Currency。日期为表格日期或 yyyy-MM-dd。同日按源表行序处理。状态为空、ACTIVE、CONFIRMED 或 FINAL 才可试算。SourceRecordID 按账户、来源及文件联合查重。
- BUY、SELL、MATURITY 填正 Quantity 和 GrossAmount，毛额空时按数量乘 UnitPrice。Fee、Tax、OtherCost 均为正数。DIVIDEND、INTEREST、REINVEST 使用毛额或 Income，再投还需要正份额。独立 FEE、TAX 用 GrossAmount，避免重复扣费。DEPOSIT、WITHDRAWAL 不填资产，金额为实际正金额。
- 非人民币需要 FX_Rates 的原币兑 CNY 有效记录。只取交易日或更早的汇率。已存的派生列不作为计算输入。
- 目前不处理 SPLIT、TRANSFER、FX 及部分未确认记录，遇到这些记录会停止试算。此入口不解析原始账单、不写回表格、不触发真实行情请求。
