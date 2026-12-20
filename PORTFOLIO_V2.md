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

## V2 自动更新

同步根目录所有 gs 文件及 appsscript.json，保留清单中的 Sheets v4 高级服务。如果同步工具跳过清单，在 Apps Script 的“服务”中添加 Google Sheets API，标识符 Sheets。刷新绑定的 V2，运行离线自检，再运行“一键更新全部”。首次运行按提示授权。没有交易时跳过全部写入。

- 一键更新全部先补历史行情与汇率，再按自然日从首笔交易重放到上海当天。使用历史收盘价，不提供实时行情。更新行情及汇率仅刷新缓存。用缓存重算不访问外部行情，仍会从 Statements 重新生成账单净值。
- 每日任务默认关闭。启用后由创建者在上海时间 07:00 至 08:00 运行同一流程。只由一个用户启用，关闭操作只移除当前用户的 scheduledPortfolioV2 触发器。定时错误查看 Apps Script 执行记录。
- 人工或 AI 维护 Accounts、Assets、Statements 和 Transactions 的 A:N、T:Y。O:S 为脚本回填区。持仓、现金、每日资产、盈亏归因、Checks 是全量重建表，Config C9/C10 保存更新时间和 XIRR。Prices、FX_Rates 为程序管理的值缓存，勿放公式。Statement 来源行由账单重建，手动价格用 MANUAL 来源。
- 资产类型 STOCK、ETF、WEALTH_MANAGEMENT、DEPOSIT 等。理财标明 WEALTH_MANAGEMENT 或 PriceSource=STATEMENT，账单填 StatementDate、ValuationDate、AccountID、AssetID、Currency、Quantity、NAV 及 MarketValue。Adjustment 用于对账，修订估值应修改 NAV。账单前的理财按成本估算并标记 ESTIMATED，当前仍无估值则停止。证券及外汇首个有效价格之前禁止倒填，后续沿用最近值并检查时效。
- 证券现金以 CASH_币种 虚拟持仓参与权重，不重复计入总额。可在 Assets 中维护 CASH_CNY 等分类以便展示。每日按原币资产变动乘当日汇率，汇兑项用期初价值乘汇率变化。费用已含在交易损益内，不再重复扣减。XIRR 按投资者方向，未找到异号求根区间时留空。
- 结构、交易和余额错误在写入前终止。锁防止并发执行，提交前再次比较输入。单次 Sheets API 批量提交，失败时不分段覆盖。检查表列出当次行情及账单警告。空表不会删除已发布结果。同步时避免同时编辑输入。
- 目前不解析原始文件，不支持拆股、换汇和内部划转。历史来源、Apps Script 运行时限及单次请求大小可能限制大批量回填。未连接真实账户测试，初次导入请核对日末现金和持仓。
- 离线测试执行 node tests/portfolioV2.cjs 和 node tests/updateV2.cjs。外部服务与写回均使用模拟对象。
