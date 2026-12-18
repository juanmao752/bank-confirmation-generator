"""Field names shared by the Excel readers, preflight, and Word writer."""

import re
import unicodedata


def key(value):
    text = unicodedata.normalize("NFKC", str(value or "")).lower()
    return re.sub(r"[\s:：()（）/\\\[\]【】·_，,+、.-]", "", text)


META = {
    "number": ("confirmationNumber", "函证编号", "发函编号", "询证函编号", "银行询证函编号"),
    "serial": ("serialNumber", "函证索引", "索引号", "发函索引", "函证索引号"),
    "bank": ("consigneeCompany", "bank", "函证收件银行", "函证收件人", "银行名称", "被询证银行", "询证函收件人"),
    "opening_bank": ("openingBank", "开户银行", "开户行", "开户行名称", "开户网点"),
    "company": ("companyName", "authorizedCustomerName", "被函证单位", "被审计单位", "公司名称", "被审计单位名称",
                "被函证公司名称", "授权客户名称"),
    "firm": ("firm", "受聘机构", "会计师事务所", "保荐机构"),
    "period": ("fiscalPeriod", "会计期间", "审计期间"),
    "purpose": ("purpose", "函证业务类型", "审计业务类型", "函证目的"),
    "engagement_standard": ("engagementStandard", "函证依据", "业务准则"),
    "reply_to": ("replyTo", "回函收件单位", "回函收件人"),
    "reply_addr": ("replyAddress", "回函地址", "邮寄回函地址"),
    "contact": ("replyContact", "联系人", "回函联系人"),
    "phone": ("replyPhone", "电话", "回函电话", "回函联系电话"),
    "zipcode": ("zipCode", "邮编", "邮政编码"),
    "email": ("replyEmail", "电子邮箱", "回函邮箱"),
    "debit_account": ("authPayAccount", "paymentAcount", "扣款账号", "授权账号", "付款账号"),
    "base_date": ("baseDate", "函证基准日", "询证基准日", "函证截止基准日", "询证函基准日"),
    "close_start": ("closeStart", "销户查询起始日", "销户期间起始日"),
    "close_end": ("closeEnd", "销户查询截止日", "销户期间截止日"),
    "signing_date": ("signingDate", "落款日期", "签章日期"),
    "handler": ("handler", "公司经办人"),
    "handler_role": ("handlerRole", "经办人职务"),
    "handler_phone": ("handlerPhone", "经办人电话"),
    "acceptance_info": ("acceptanceInfo", "补充受理信息", "范围补充说明"),
    "scope": ("inquiryScope", "函证项目", "函证范围"),
    "negative": ("negativeScope", "函证结果为无的项目", "明确无的项目"),
    "candidate_start": ("startDate", "函证起始日期"),
    "candidate_end": ("endingDate", "函证截止日期"),
    "candidate_contact": ("registerAccoutant", "registerAccountant", "注册会计师"),
    "candidate_phone": ("projectTeamPhone", "项目组电话"),
    "candidate_email": ("projectEmail", "项目组邮箱"),
}
META_LABELS = {
    "number": "函证编号", "serial": "函证索引", "bank": "函证收件银行", "company": "被函证单位",
    "opening_bank": "开户银行",
    "firm": "受聘机构", "period": "会计期间", "purpose": "业务类型", "engagement_standard": "函证依据",
    "reply_to": "回函收件单位", "reply_addr": "回函地址", "contact": "联系人", "phone": "电话",
    "zipcode": "邮编", "email": "电子邮箱", "debit_account": "扣款账号", "base_date": "函证基准日",
    "close_start": "销户查询起始日", "close_end": "销户查询截止日", "signing_date": "落款日期",
    "handler": "公司经办人", "handler_role": "经办人职务", "handler_phone": "经办人电话",
    "acceptance_info": "补充受理信息", "scope": "函证项目", "negative": "函证结果为无的项目",
    "candidate_start": "函证起始日期", "candidate_end": "函证截止日期",
    "candidate_contact": "注册会计师", "candidate_phone": "项目组电话", "candidate_email": "项目组邮箱",
}
DETAIL = {
    "item": ("item", "业务类型", "业务类别", "函证事项", "科目"),
    "account_name": ("bankAccountName", "账户名称", "账户名", "户名", "银行户名", "账户户名"),
    "account": ("bankAccount", "银行账号", "银行帐号", "账号", "帐号", "银行账户号码", "银行账户号",
                "结算账户账号", "银行结算账号/借据编号/贷款账号"),
    "loan_account": ("loanAccount", "借款账号", "贷款账号", "借据编号"),
    "currency": ("requestAmountForeignCurrency", "currencyType", "币种", "原币币种", "货币", "货币种类"),
    "rate": ("interestRate", "利率", "年利率"),
    "account_type": ("accountType", "账户类型", "存款类型"),
    "amount": ("requestAmount", "poolAmount", "原币余额", "余额（原币）", "原币金额", "金额（原币）", "询证金额", "担保余额",
               "担保金额", "票面金额", "信用证金额", "未履行的合约买卖金额", "buySellMoney", "资金归集金额",
               "截至函证基准日拨入或拨出资金余额（拨出填列正数，拨入填列负数）"),
    "ambiguous_amount": ("余额", "账户余额", "借款余额", "期末余额", "金额", "账面余额", "账面金额", "期末账面余额"),
    "cny_amount": ("requestAmountCny", "折人民币金额", "余额（人民币）", "折合人民币", "人民币余额",
                   "人民币金额", "折合人民币余额", "折合人民币金额"),
    "local_amount": ("functionalCurrencyAmount", "本位币余额", "本位币金额", "记账本位币余额", "记账本位币金额",
                     "余额（本位币）", "金额（本位币）"),
    "pool": ("capitalAccount", "是否资金归集", "是否属于资金归集（资金池或其他资金管理）账户"),
    "open_date": ("beginningAndEndingDates", "起始日期", "存款起始日"),
    "end_date": ("terminationDate", "终止日期", "存款终止日"),
    "restriction": ("otherRestrict", "是否受限", "是否存在冻结、担保或其他使用限制", "是否被用于担保或存在其他使用限制"),
    "remark": ("remark", "备注", "说明"),
    "borrower": ("borrower", "借款人名称", "借款人"),
    "loan_date": ("borrowingDate", "借款日期", "放款日"),
    "maturity": ("maturityDate", "到期日", "到期日期", "endingDate2", "担保到期日", "产品到期日"),
    "pledge": ("pledgeOrBondsman", "collateral", "抵质押品或担保人", "抵（质）押品/担保人", "抵（质）押品"),
    "close_date": ("closeDate", "销户日期", "注销账户日", "销户日"),
    "counterparty": ("loanToOrFrom", "资金借入方", "资金借出方"),
    "term": ("term", "贷款起止日期"),
    "term_start": ("委托贷款起始日", "贷款开始日期"),
    "term_end": ("endDate", "委托贷款截止日", "贷款截止日期"),
    "guaranteed": ("guaranteeName", "被担保人"),
    "guarantee_type": ("guaranteeStyle", "担保方式"),
    "contract": ("contractNo", "担保合同编号", "合约号码", "合约编号"),
    "draft": ("draftNo", "银行承兑汇票号码", "商业汇票号码", "票据号码"),
    "draft_date": ("draftDate", "出票日", "出票日期"),
    "acceptor": ("acceptor", "承兑人名称"),
    "discount_date": ("discountDate", "贴现日", "贴现日期"),
    "discount_rate": ("discountRate", "贴现率"),
    "discount_amount": ("discountNetAmount", "贴现净额"),
    "credit_number": ("lcNo", "信用证号码", "信用证编号"),
    "beneficiary": ("favoree", "受益人"),
    "unused": ("balanceAmount", "未使用金额"),
    "fx_type": ("dealType", "类别", "合约类别"),
    "sell_currency": ("sellCurrency", "贵行卖出币种", "卖出币种"),
    "buy_currency": ("buyCurrency", "贵行买入币种", "买入币种"),
    "fx_rate": ("rate", "汇率"),
    "settlement": ("settlementDate", "交收日期"),
    "security_name": ("fileName", "证券或其他产权文件名称", "证券名称"),
    "security_number": ("fileNo", "证券代码或产权文件编号"),
    "quantity": ("fileCount", "数量"),
    "product": ("productName", "产品名称"),
    "product_type": ("productType", "产品类型", "产品类型（封闭式/开放式）"),
    "share": ("holdShare", "持有份额"),
    "nav": ("netValueProduct", "产品净值"),
    "purchase_date": ("acquisitionDate", "购买日", "购买日期"),
    "provider": ("provideName", "资金提供机构名称"),
    "provider_account": ("provideAccount", "资金提供机构账号"),
    "user_company": ("useName", "资金使用机构名称"),
    "user_account": ("useAccount", "资金使用机构账号"),
    "legacy_blank": ("isBlankContent", "本项所有栏位是否填充无格式二是否函证本项", "是否填充无"),
}

ITEMS = {
    "1": ("银行存款", ("account_name", "account", "currency", "rate", "account_type", "amount",
                  "pool", "open_date", "end_date", "restriction", "remark")),
    "2": ("银行借款", ("borrower", "loan_account", "currency", "amount", "loan_date", "maturity",
                  "rate", "pledge", "remark")),
    "3": ("注销的银行存款账户", ("account_name", "account", "currency", "close_date")),
    "4": ("本公司作为委托人的委托贷款", ("account_name", "account", "counterparty", "currency",
                               "rate", "amount", "term", "remark")),
    "5": ("本公司作为借款人的委托贷款", ("account_name", "account", "counterparty", "currency",
                               "rate", "amount", "term", "remark")),
    "6a": ("本公司向其他单位提供的担保", ("guaranteed", "guarantee_type", "currency", "amount",
                               "maturity", "contract", "remark")),
    "6b": ("银行向本公司提供的担保", ("guaranteed", "guarantee_type", "currency", "amount",
                             "maturity", "contract", "remark")),
    "7": ("未支付的银行承兑汇票", ("draft", "account", "currency", "amount", "draft_date", "maturity", "pledge")),
    "8": ("已贴现未到期的商业汇票", ("draft", "acceptor", "currency", "amount", "draft_date", "maturity",
                            "discount_date", "discount_rate", "discount_amount")),
    "9": ("托收的商业汇票", ("draft", "acceptor", "currency", "amount", "draft_date", "maturity")),
    "10": ("不可撤销信用证", ("credit_number", "beneficiary", "currency", "amount", "maturity", "unused")),
    "11": ("外汇买卖合约", ("fx_type", "contract", "sell_currency", "buy_currency", "amount", "fx_rate", "settlement")),
    "12": ("托管的证券或其他产权文件", ("security_name", "security_number", "quantity", "currency", "amount")),
    "13": ("未到期银行理财产品", ("product", "product_type", "currency", "share", "nav", "purchase_date",
                          "maturity", "restriction")),
    "14": ("其他", ("remark",)),
    "annex": ("资金归集附表", ("sequence", "provider", "provider_account", "user_company", "user_account", "currency",
                         "amount", "remark")),
}

ITEM_NAMES = {
    "1": ("存款", "银行存款补充信息", "存款明细", "银行存款明细", "银行存款账户明细"),
    "2": ("借款", "贷款", "银行借款补充信息", "借款明细", "银行借款明细", "银行贷款明细"),
    "3": ("销户", "注销账户", "已销户账户", "注销银行存款账户", "已销户清单", "销户账户清单"),
    "4": ("委托贷款委托人",),
    "5": ("委托贷款借款人",),
    "6a": ("担保1", "担保6a", "提供担保", "本公司为其他单位提供的以贵行为担保受益人的担保", "担保（包含保函）提供"),
    "6b": ("担保2", "担保6b", "收到担保", "贵行向本公司提供的担保", "担保（包含保函）接受"),
    "7": ("应付票据",),
    "8": ("票据贴现",),
    "9": ("票据托收",),
    "10": ("信用证",),
    "12": ("托管的有价证券或其他产权文件", "有价证券和其他产权文件"),
    "13": ("理财产品",),
    "14": ("其他重大事项",),
    "annex": ("附表", "资金归集", "资金池", "资金归集（资金池或其他资金管理）账户具体信息",
              "附表资金归集（资金池或其他资金管理）账户具体信息"),
}
ITEM_LOOKUP = {
    key(name): code
    for code, (label, _) in ITEMS.items()
    for name in (code, label, *ITEM_NAMES.get(code, ()))
}


def item_id(value):
    # Never collapse ranges such as "1-3" or ".xls" numeric 1.0 into item 13/10.
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = unicodedata.normalize("NFKC", str(value or "")).strip()
    normalized = key(text)
    if normalized in ITEM_LOOKUP:
        if normalized in ITEMS and normalized != text.lower():
            return None
        return ITEM_LOOKUP[normalized]
    if normalized.startswith("6担保"):
        return {"6担保1": "6a", "6担保2": "6b"}.get(normalized)
    numbered = re.match(r"^(1[0-4]|[1-57-9])\s*[.、)](?!\s*\d)", text)
    if numbered:
        return numbered.group(1)
    if "资金归集" in normalized and "账户具体信息" in normalized:
        return "annex"
    return None


LABELS = {**{field: aliases[-1] for field, aliases in DETAIL.items()}, **META_LABELS}
LABELS.update({
    "account": "银行账号", "loan_account": "借款账号", "amount": "原币余额或金额", "currency": "币种",
    "rate": "利率（注明单位）", "maturity": "到期日期", "item": "业务类型", "remark": "备注", "sequence": "序号",
})

IDENTIFIERS = {"number", "serial", "account", "loan_account", "provider_account", "user_account", "debit_account",
               "draft", "credit_number", "contract", "security_number", "phone", "handler_phone", "zipcode"}
DATE_FIELDS = {"base_date", "close_start", "close_end", "signing_date", "open_date", "end_date", "loan_date",
               "maturity", "close_date", "term_start", "term_end", "draft_date", "discount_date", "settlement",
               "purchase_date"}
AMOUNTS = {"amount", "ambiguous_amount", "cny_amount", "local_amount", "discount_amount", "unused", "quantity", "share", "nav"}
AUDIT_PURPOSES = {"审计", "财务报表审计", "年度财务报表审计", "年报审计"}
FORMAT2_IDENTIFIERS = {"1": "account", "2": "loan_account", "3": "account"}
COMMON_REQUIRED = ("number", "company", "bank", "firm", "period", "purpose", "reply_to", "reply_addr", "contact",
                   "phone", "zipcode", "email", "debit_account", "base_date")
FULL_SCOPE = tuple(ITEMS)


CONFIRMATION_CANDIDATES = {
    "base_date": "candidate_end",
    "contact": "candidate_contact",
    "phone": "candidate_phone",
    "email": "candidate_email",
}
