Option Explicit
Option Private Module

Public Const TABLE_STYLE_NAME As String = "TableStyleMedium2"
Public Const CP_SJIS As Long = 932

Public Const MAX_HISTORY_DATES As Long = 10
Public Const TOP50_THRESHOLD As Long = 50
Public Const HISTORY_START_COL As Long = 20

Public Const EXCEPTION_MARK As String = "●●"
Public Const KEYWORD_DIRECT_LONG As String = "直送"
Public Const TARGET_FILTER_FLAG As Long = 1

Public Const SPECIAL_SUPP_CODE As String = "9092"
Public Const SPECIAL_CUST_NAMES As String = "サンマート,ﾌｧﾐﾘ,ｴｺﾋﾟｱ,石原,土佐山田,ノア,かがみの"
Public Const SPECIAL_RULE_NAME As String = "15:30以降マルツネ"

Public Const RULE_NAME_SALES_DATE As String = "売上日"
Public Const RULE_NAME_HOLIDAY As String = "売上日×仕入先"
Public Const RULE_NAME_ROUTE_SALE As String = "売上日×ルート"
Public Const RULE_NAME_CUST_SALE As String = "売上日×得意先"
Public Const RULE_NAME_ORDER_DAY As String = "曜日"
Public Const RULE_NAME_ORDER_PRODUCT As String = "曜日×商品"
Public Const RULE_NAME_IRREGULAR As String = "曜日×仕入先"
Public Const RULE_NAME_ROUTE_WEEK As String = "曜日×ルート"
Public Const RULE_NAME_CUST_WEEK As String = "曜日×得意先"

Public Const SH_SETTINGS As String = "設定"

Public Const SH_MST_WEEK As String = "曜日"
Public Const SH_MST_IRREGULAR As String = "曜日×仕入先"
Public Const SH_MST_ROUTE_WEEK As String = "曜日×ルート"
Public Const SH_MST_PROD_WEEK As String = "曜日×商品"
Public Const SH_MST_CUST_WEEK As String = "曜日×得意先名"
Public Const SH_MST_DATE As String = "売上日"
Public Const SH_MST_HOLIDAY As String = "売上日×仕入先"
Public Const SH_MST_ROUTE_SALE As String = "売上日×ルート"
Public Const SH_MST_CUST_SALE As String = "売上日×得意先名"
Public Const SH_MST_SPECIAL As String = "特例許可"
Public Const SH_MST_50 As String = "50"
Public Const SH_MST_SHORT As String = "欠品"
Public Const SH_MST_ATTEN As String = "注意"

Public Const SH_OUT_TOP50 As String = "50以上"
Public Const SH_OUT_ORDER As String = "誤発注"
Public Const SH_OUT_SHORT As String = "欠品"
Public Const SH_OUT_ATTEN As String = "注意"
Public Const SH_OUT_PRICE As String = "単価"
Public Const SH_OUT_DUPLI As String = "重複確認"
