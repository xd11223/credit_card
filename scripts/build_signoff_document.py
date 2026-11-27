"""Build the customer-facing scope, acceptance and payment sign-off package."""
from pathlib import Path
from decimal import Decimal as D
from xml.sax.saxutils import escape
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor
from PIL import Image
import subprocess, shutil, json

ROOT=Path(__file__).resolve().parents[1]
DATE='2026-11-26'
STEM=f'信用卡代收平台功能範圍暨驗收簽署書_v1.0_{DATE}'
DOCX=ROOT/'output/docx'/f'{STEM}.docx'
PDF=ROOT/'output/pdf'/f'{STEM}.pdf'
TMP=ROOT/'tmp/signoff-document'
SOURCE=ROOT/'交付文件'/f'{STEM}.md'
for p in [DOCX.parent,PDF.parent,TMP,SOURCE.parent]:p.mkdir(parents=True,exist_ok=True)
FONT='Microsoft JhengHei'
PAGES=[]
def page(title, *blocks): PAGES.append((title,blocks))
def p(t):return ('p',t)
def h(t):return ('h',t)
def bullets(*items):return ('bullets',items)
def table(headers,rows,widths):return ('table',(headers,rows,widths))
def eq(t):return ('eq',t)
def figure(name,caption):return ('figure',(name,caption))

page('信用卡代收平台功能範圍暨驗收簽署書',
 p('本文件供委託方與承作方確認第一階段系統功能、交付成果、驗收方式與付款節點，作為專案報價及執行範圍附件。系統提供玩家信用卡入金與商戶結算管理，由外部財務人工執行 USDT 轉帳。'),
 table(['文件項目','填寫內容'],[
 ('文件版本與日期','v1.0　2026-11-26'),('專案名稱','信用卡代收與商戶結算管理平台'),
 ('甲方 委託方','公司／姓名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 ('乙方 承作方','公司／姓名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 ('文件及報價編號','＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 ('總價與計價幣別','幣別：＿＿＿＿　金額：＿＿＿＿＿＿＿＿'),
 ('價款稅別','□ 含稅　□ 未稅　其他：＿＿＿＿＿＿＿＿'),
 ('預計專案期間','＿＿＿＿年＿＿月＿＿日至＿＿＿＿年＿＿月＿＿日'),
 ('上線環境與位置','測試環境：＿＿＿＿　正式環境：＿＿＿＿'),
 ],[1.65,5.45]),
 h('簽署範圍摘要'),
 bullets('第一階段實際整合 Fiuu 一家上游；系統結構支援後續增加不同上游，新增供應商的實際串接另行估工。',
 '交付總控後台、商戶後台、代理後台、玩家收銀台及商戶 API；客服與財務在總控內依權限操作。',
 '本文件列出 F01 至 F16 功能，以及 A01 至 A16 驗收項目。財務待定規則集中於規則確認附件，不因留白而自動承諾任意流程。'),
 p('金額、付款比例、交付日期、保固及其他留白，應於正式簽署前由雙方填妥；未勾選的商務選項仍待雙方確認。簽署頁位於本文件最後。'))

page('一 系統角色與前半部功能範圍',
 table(['操作端','功能與權限範圍'],[
 ('總控','管理上游渠道、商戶、代理、費率、匯率、額度、權限及稽核。'),
 ('客服','依授權開戶、配置渠道與報價、停用／恢復、查單、核對及轉交財務；不能人工改信用卡付款結果。'),
 ('財務','核對請款及入款、選單轉 U、確認商戶／代理下發、處理凍結及人工帳務作業。'),
 ('商戶','查自身訂單、餘額與帳表，申請 USDT 下發；主帳號建立子帳號及授權。'),
 ('代理','查看自身商戶與佣金資料並依資格申請下發；不能建立／修改商戶、配置渠道、改價或開關渠道。'),
 ('玩家','透過收銀台選渠道並確認金額，跳轉 Fiuu 輸入卡片資料及驗證。'),
 ],[1.0,6.1]),
 table(['編號','功能','交付內容'],[
 ('F01','商戶 API','入金建單、查單、商戶餘額查詢、結果 callback、驗簽與重送防重。'),
 ('F02','玩家收銀台','依商戶配置列渠道、獨立排序、對外名稱、金額及費用確認、五種語言。'),
 ('F03','Fiuu 串接','上游承載付款頁、有效通知核對、訂單回查、未知及矛盾結果紀錄。'),
 ('F04','訂單管理','平台／商戶／上游單號關聯，玩家識別碼、逐單費率與金額資料、查詢及授權匯出。'),
 ('F05','商戶帳號管理','開戶、原始幣別及語言、直屬／單一代理歸屬、主帳號開子帳號及授權。'),
 ('F06','代理管理','總部與單層代理；逐渠道配發、報價基準、歷史佣金及商戶歸屬紀錄。'),
 ('F07','渠道及報價','一筆設定對應一組上游帳號及一個刷卡幣別；成本、加價、玩家費、開關與操作紀錄。'),
 ('F08','每日換匯','人工維護商戶建單幣別至刷卡幣別匯率，保存每單適用匯率與換算依據。'),
 ],[.5,1.15,5.45]))

page('二 玩家入金與付款結果流程',
 figure('payment','圖一 正式成單 選渠道 上游付款與結果通知'),
 bullets('包網呼叫入金 API 時即正式成單，平台回傳平台單號、商戶單號對應及收銀台 URL；玩家識別碼為必填，同商戶同玩家須使用固定值。',
 '收銀台依商戶獲配渠道、開關、換匯、費用及各層額度篩選。玩家只能選渠道並確認，不得更改原始入金金額。',
 '選渠道後將渠道、當筆匯率、費率及計算結果填入同一平台單號；選定渠道後不可變動，不另建第二張平台單。',
 '玩家確認前顯示原始金額／幣別、刷卡金額／幣別及平台外加費，並提示發卡銀行可能另收海外費用。卡號、安全碼與驗證資料由上游付款頁處理。',
 '送上游前再檢查渠道及所有適用額度並一次占用；已送交易之後即使渠道關閉，仍按原單處理上游結果。',
 '以驗證後的上游通知或回查確認結果，再通知包網，由包網上分。瀏覽器返回不作為成功依據。成功不改普通失敗，失敗不改成功；矛盾結果記異常查核。'),
 h('待選期限與失效'),
 p('從正式成單開始計時，未選渠道預設 120 秒後平台失效並 callback 包網；全平台共用秒數參數，僅總控技術可改，改值只影響新單。無任何可用渠道時立即失效，提示對應語言的「無渠道，請尋找客服」。已送上游或結果未知的付款，不因這段待選期限而判失敗。'),
 p('同商戶同單號同資料重送回原單與目前狀態，不同資料拒絕；原單失敗重付須新單號。未知結果保留查核，不據此釋放占用或允許原單重新刷卡。'))

page('三 後半部功能與渠道額度',
 table(['編號','功能','交付內容'],[
 ('F09','多層渠道額度','渠道總量、代理－渠道、商戶－渠道日／月額度，以及商戶單筆最小／最大額度。'),
 ('F10','財務請款對帳','逐單或批次記錄人工請款、對帳及實際到款確認，關聯上游明細與憑證。'),
 ('F11','USDT 歸戶','財務選符合資格訂單與換算幣別，輸入匯率，逐單算商戶／代理／公司份額後歸戶。'),
 ('F12','下發與佣金','商戶／代理以 USDT 金額及本次地址申請、立即占用、人工確認、外部財務轉帳紀錄。'),
 ('F13','問題款與爭議','記錄上游異常原因，凍結該筆未下發商戶款及未結算佣金，保留原單與人工處理紀錄。'),
 ('F14','卡片風控','依上游可取得的 token／fingerprint 等欄位實作黑名單；實際可用條件須以帳號樣本確認。'),
 ('F15','權限與稽核','角色、商戶／代理資料範圍、敏感金額隔離、登入 IP 白名單及操作紀錄。'),
 ('F16','Telegram 對應','由平台人員設定各商戶 TG 群組；通知事件與發送策略依規則確認附件另行定稿。'),
 ],[.5,1.15,5.45]),
 h('額度與開關的驗收基準'),
 bullets('額度採含玩家費的最終實刷金額，GMT+8 每日 00:00 切日、每月 1 日 00:00 切月；送上游前原子檢查並占用所有適用層級。成功轉已用，確定失敗釋放，未知保留。',
 '代理商戶走渠道→代理→商戶，直屬商戶走渠道→商戶。可重疊分配，但單一數值上限不能超過上層；實際交易合計仍受上層總額限制。',
 '商戶／代理日月額度可自訂或沿用上層；渠道總額可設不限額，仍受上游真實限制。商戶單筆最小／最大可明確勾選不限額。',
 '渠道／代理調整日上限保留已用與占用；三層月上限修改均保留。商戶日額度另保留已用或重新計算兩模式，重算不改歷史或上層／月額度。',
 '總開關關閉連動關閉商戶渠道；總開關開啟不自動恢復商戶。提供關閉所有渠道功能，修正後由授權人員逐一重新開啟。'))

page('四 財務歸戶與人工下發流程',
 figure('finance','圖二 上游款項核對 USDT 歸戶與人工下發'),
 bullets('付款成功與完成請款、上游結算、實際到款分開記錄。付款成功不能直接視為可下發；請款、報表對帳及實際入款由財務人工確認。',
 '財務選擇已請款、實際到款、已人工核對且未凍結／未重複歸戶的訂單，確認各筆實際費用與入款依據。',
 '轉 U 計算基礎可選刷卡幣別或實際入款幣別；各方份額依原訂單逐筆計算，不能以批次平均分攤佣金。實際入款路徑需該單對應匯率。',
 '財務輸入該批換算資料，計算商戶、代理及公司應歸戶 USDT；USDT 精度、進位及零頭規則按規則確認附件完成確認。',
 '商戶主帳號或有申請權限的子帳號提出 USDT 下發單，輸入金額及本次地址；送出立即占用，不能重複申請同一可用款。',
 '客服依授權確認後交財務核對，實際轉帳由外部財務執行；系統保存確認與付款紀錄，不串接資金池、不自動上鏈出款。',
 '代理佣金逐單計算；對應商戶款已下發且無凍結等限制後，才可申請代理佣金下發。實際下發結果與歷史紀錄可追溯原單。'),
 h('商戶與客服看到的資料'),
 p('商戶、代理的畫面、API、通知、統計及匯出不揭露玩家外加費與含費實刷額；內部查單依權限可核對完整費用。客服可查訂單與來源紀錄、協助核對或觸發回查，不能人工指定信用卡付款成功或失敗。'),
 p('爭議款、可下發及申請占用須可區分；詳細餘額分類、事後取消／拒付扣回、下發異常與解凍規則集中於規則確認附件定稿，尚未確認的負餘額不作預設功能。'))

page('五 名詞與費用計算基準',
 table(['名詞','定義'],[
 ('商戶建單幣別','包網開戶時設定的原始幣別；不可修改，換幣別須另開商戶帳號。'),
 ('刷卡幣別','玩家選定渠道送上游付款的目標幣別，一條渠道固定一個刷卡幣別。'),
 ('上游結算幣別','上游報表或合約用於計價結算的幣別；配置值與實際報表值分開保存。'),
 ('實際入款幣別','上游實際將款項交付我方財務／銀行帳戶的幣別，可能與刷卡幣別不同。'),
 ('轉 U 基礎幣別','財務採用刷卡幣別或實際入款幣別，計算各方份額再換算 USDT。'),
 ('渠道成本','上游收取的百分比加單筆固定費，按玩家實刷金額計算；實際收費以資料核對。'),
 ('商戶內扣費','商戶報價的百分比加單筆固定費，按不含玩家外加費的換算本金計算。'),
 ('玩家外加費','在換算本金上額外加收的費用；由玩家承擔，平台負擔其衍生上游成本。'),
 ],[1.35,5.75]),
 h('逐單計算方式'),
 eq('B = RoundHalfUp(A × R, 6)'),
 eq('BF = B × r_player + f_player'),
 eq('C = RoundHalfUp(B + BF, 2)'),
 eq('UC = C × r_upstream + f_upstream'),
 eq('M = B - MF'),
 eq('AF = MF - HF'),
 eq('G = C - UC - M - AF'),
 p('A 為原始金額，R 為建單幣別至刷卡幣別匯率，B 為六位換算本金，BF 為玩家費，C 為兩位實刷額，UC 為上游成本，MF 為商戶內扣費，HF 為總部對代理費用，M 為商戶款，AF 為代理佣金，G 為公司剩餘款。直屬商戶 AF 為 0。'),
 p('所有報價僅有百分比加固定費，沒有最低手續費。固定費跟隨刷卡幣別。內部費用與佣金保留精確十進位計算結果；實刷進位尾差反映公司剩餘款，不改商戶款及佣金。'))

page('六 手續費與轉 U 說明範例',
 p('以下為便於確認功能的假設費率與匯率，並非 Fiuu 合約報價或即時行情；正式帳務仍須核對本案實際費用、入款及財務規則。'),
 table(['計算項目','計算方式','結果'],[
 ('商戶原始本金','100 SGD × 20 TWD／SGD','2,000 TWD'),
 ('玩家外加費','2,000 × 0.5% + 1','11 TWD'),
 ('玩家實際刷卡','2,000 + 11','2,011 TWD'),
 ('上游渠道成本','2,011 × 3% + 4','64.33 TWD'),
 ('上游扣費後淨額','2,011 − 64.33','1,946.67 TWD'),
 ('商戶內扣費','2,000 × 5% + 4','104 TWD'),
 ('直屬商戶可歸戶款','2,000 − 104','1,896 TWD'),
 ('公司剩餘款','1,946.67 − 1,896','50.67 TWD'),
 ],[1.5,3.65,1.95]),
 p('其中玩家費 11 TWD 也會被上游收取 3%，即額外成本 0.33 TWD，由平台吸收。玩家付 2,011 TWD，包網上分仍依原始訂單 100 SGD，商戶可歸戶款為 1,896 TWD。'),
 h('有代理時的差額佣金'),
 p('沿用相同本金及玩家費，假設總部對代理報價 5%＋4，代理名下商戶最終報價 6%＋6。則總部對代理費為 104 TWD、商戶內扣費 126 TWD、代理佣金 22 TWD、商戶款 1,874 TWD；公司剩餘款仍為 50.67 TWD。報價皆由授權客服／總控維護。'),
 h('同一筆直屬商戶款的兩種轉 U 基礎'),
 table(['財務選擇','假設換算資料','商戶／公司結果'],[
 ('刷卡幣別 TWD','1 USDT = 30 TWD','商戶 63.2 USDT；公司 1.689 USDT'),
 ('實際入款 MYR','1 TWD = 0.14 MYR；1 USDT = 4.2 MYR','商戶 265.44 MYR → 63.2 USDT；公司 7.0938 MYR → 1.689 USDT'),
 ],[1.35,2.75,3.0]),
 p('範例刻意使用等值匯率便於比對。實際換匯可能造成匯差；逐單入款匯率與憑證須能核對，不直接以付款 callback 假定已取得完整結算明細。本例不決定 USDT 下發小數位或零頭處理規則。'))

page('七 功能驗收案例前半部',
 p('雙方依下列案例於約定測試環境執行，保存測試資料、畫面、API 結果或稽核紀錄。可用模擬資料驗證平台行為，但 Fiuu 真實串接須另有本案測試帳號或書面同意的可用驗證方式。'),
 table(['編號','對應功能','可檢查的完成標準'],[
 ('A01','F01 建單與查單','包網提供穩定玩家識別碼後取得平台單號及 URL；漏傳／空值拒絕；同單同資料重送回原單，不同資料拒絕。'),
 ('A02','F02 收銀台','商戶甲可排 A→B、商戶乙排 B→A；顯示獨立對外名稱，依商戶語言呈現英／簡中／繁中／越南文／馬來文，玩家不能改原始金額。'),
 ('A03','F03 上游付款','選渠道後補原平台單並跳轉上游；有效通知或回查只處理一次結果，重複通知不重複入帳；返回頁不能偽造成功。'),
 ('A04','F04 訂單紀錄','同單可查平台／商戶／上游單號、玩家識別與當筆計費快照；改現行設定不回寫舊單；所選渠道不能更換。'),
 ('A05','F05 商戶帳號','客服／總控開戶建立主帳號；主帳號可建立子帳號並按權限限制下發；不同商戶資料不可互查。商戶幣別變更須另開帳號。'),
 ('A06','F06 代理歸屬','只設單層代理；商戶只屬一個代理或直屬總部。代理不能配置商戶渠道、改價或開關；轉代理限 GMT+8 每月 1 日，先停對接與渠道，立即使待選舊單失效、清配置重配；已送交易及歷史沿原單。'),
 ('A07','F07 渠道報價','同上游不同帳號可建不同暱稱渠道；一渠道一刷卡幣別。百分比及固定費加價不可為負，費率低於上層基準不得儲存／重新開啟。'),
 ('A08','F08 匯率精度','以第六部分範例重現金額；本金取六位、加玩家費後總額 Half Up 兩位。改每日匯率不改舊單快照。'),
 ],[.55,1.05,5.5]),
 p('付款查核特別案例：未知保留；失敗為終態；上游矛盾結果產生異常查核紀錄，不提供人工改付款成功／失敗。未選渠道 120 秒期限、無渠道立即失效及 callback 均須驗證。'))

page('八 功能驗收案例後半部',
 table(['編號','對應功能','可檢查的完成標準'],[
 ('A09','F09 額度','按含費實刷 C，同時檢查渠道／代理／商戶日月額度；並發不超上層合計；成功、失敗、未知及跨日結果按原占用路徑處理。'),
 ('A10','F10 請款對帳','付款成功不直接可下發；財務可記錄人工請款、核對及實際到款，對應上游訂單／批次與確認來源。'),
 ('A11','F11 轉 U','僅符合資格訂單可選入；同單不可重複歸戶；依財務確認規則逐單算商戶／代理／公司份額及兩條換算路徑。'),
 ('A12','F12 下發','商戶或授權子帳號送出申請即占用，不能重複動用；客服／財務按權限確認並記錄外部轉帳。代理佣金資格依原單且受商戶已下發條件限制。'),
 ('A13','F13 問題款','涉案未下發商戶款及未結算佣金可凍結，不能選入下發；其他正常單不受牽連。扣回／解凍依規則確認附件確認規則，不自動套用負餘額。'),
 ('A14','F14 卡片風控','依雙方確認的上游可用欄位驗證黑名單條件；內部保留原因、玩家僅見客服提示碼。平台不收完整卡資料，不以玩家識別碼提供封鎖功能。'),
 ('A15','F15 權限稽核','商戶／代理只見授權範圍，畫面、通知、API、統計、匯出均隱藏玩家費與實刷額；費率／開關／歸屬／財務異動可追操作者及前後資料。'),
 ('A16','F16 TG 對應','授權平台人員能設定商戶群組對應；事件發送依另確認的事件清單與環境驗證，不以未確認的尖峰量或發送延遲作驗收承諾。'),
 ],[.55,1.05,5.5]),
 h('驗收作業與缺失處理'),
 p('乙方交付測試版本、操作說明及驗收紀錄；甲方於＿＿個工作日內依案例提出結果與可重現缺失。乙方修正約定範圍內缺失後提供複驗。正式驗收以雙方簽認的驗收紀錄為準，逾期不自動視為驗收通過。'),
 p('影響核心收款、金額計算、重複入帳、權限或資料安全的缺失應修正並複驗；其他缺失由雙方書面確認是否列入後續修正清單及期限。新增功能或改變既定流程另依變更程序確認費用與時程。'))

page('九 範圍邊界與規則確認附件',
 h('本期不包含的功能'),
 bullets('玩家會員系統、遊戲點數或上分帳本；上分由包網系統處理。',
 '玩家出金／代付 API、玩家 USDT 儲值提領、資金池、錢包餘額查詢、自動鏈上轉帳及多鏈功能。',
 '多層代理、子代理分潤、代理自行配置商戶或操作渠道；依玩家識別碼封鎖玩家。',
 '網銀、泰國 QR、超商、電子支付或其他新增支付方式的實際串接；除 Fiuu 外其他上游實作。',
 '未確認的一般／部分退款、負餘額自動抵扣、未經確認的第三種轉 U 基礎幣別。'),
 h('規則確認附件'),
 p('下列項目需在對應模組開發前，由表列窗口提供規則並由雙方書面確認。既有核心功能仍在本期範圍內；規則若改變功能種類、計算路徑或操作角色，先完成變更估工，不直接視為既有總價涵蓋。'),
 table(['項目','仍需確認','窗口'],[
 ('B01 建單換匯','平台換匯單一模式，或同時接受商戶提供渠道本金。','甲方／業務'),
 ('B02 報價上限','除已定下限之外，是否另設加價上限。','甲方／業務'),
 ('B03 稅額','稅的實際資料及公司／商戶負擔方式。','財務／Fiuu'),
 ('B04 事後取消','各階段費用／佣金調整、解凍與額度影響。','財務'),
 ('B05 拒付追回','基數、匯率、佣金、餘額不足及追款方式。','財務'),
 ('B06 轉 U','匯率輸入、精度、進位、尾差與批次規則。','財務'),
 ('B07 下發異常','取消／駁回／未知占用、地址驗證、最低額與憑證。','財務'),
 ('B08 上線資料','簽約／收款主體、國家、首波商戶類型及上游受理資料。','甲方／Fiuu'),
 ],[1.25,4.5,1.35]),
 p('附件確認期限：＿＿＿＿年＿＿月＿＿日。F14 可用風控欄位與 F16 通知事件清單亦應於對應模組開發前確認；若上游無法提供資料，雙方先確認替代方案、範圍及驗收方式，不視為平台已具備該項能力。'))

page('十 交付成果 時程與付款節點',
 table(['階段','交付及確認內容','目標日期'],[
 ('M1 啟動與定稿','簽署範圍、測試案例、規則附件、上游與環境資料確認。','＿＿年＿＿月＿＿日'),
 ('M2 測試版交付','約定功能部署測試環境、API 文件、角色操作流程、Fiuu 串接測試紀錄。','＿＿年＿＿月＿＿日'),
 ('M3 驗收與交付','完成驗收複驗、部署／操作文件、程式與帳號移交清單、正式上線協助。','＿＿年＿＿月＿＿日'),
 ],[1.2,4.35,1.55]),
 table(['付款節點','付款條件','比例','金額'],[
 ('第一期 啟動款','本文件與報價經雙方簽署後＿＿個工作日內。','＿＿％','＿＿＿＿'),
 ('第二期 測試版款','完成 M2 交付並由雙方簽認里程碑紀錄後＿＿個工作日內。','＿＿％','＿＿＿＿'),
 ('第三期 驗收尾款','完成 M3 驗收簽認後＿＿個工作日內。','＿＿％','＿＿＿＿'),
 ],[1.15,3.65,.65,1.65]),
 p('付款比例合計應為 100%，金額合計應等於第一頁總價。收款帳戶由乙方另以正式帳務資料提供；本文件不填入 API 密鑰、卡資料或錢包私鑰。'),
 h('雙方提供與交付責任'),
 p('甲方提供商戶流程窗口、財務規則、Fiuu 可用帳號／測試權限及文件、指定環境與網域資料，並安排驗收人員。乙方完成約定程式、測試、部署說明、操作說明、API 契約及缺失修正。上游文件與實際開通能力由雙方在 M1 核對。'),
 p('外部主機、網域、第三方帳號費及實際交易費：□ 已含本報價　□ 另計　細項：＿＿＿＿＿＿＿＿。原始碼及資料庫結構交付：□ 包含　□ 另附約定；移交／使用條件：＿＿＿＿＿＿＿＿。'),
 p('保固：驗收簽認後＿＿個月，涵蓋本文件範圍內可重現程式缺失；新增功能、外部介面改版、額外維運與服務時段另行約定。維運窗口及回應安排：＿＿＿＿＿＿＿＿。'),
 h('時程調整與需求變更'),
 p('甲方資料、帳號權限、規則附件或上游能力若未按期就緒，雙方書面確認受影響里程碑與更新日期，其餘可獨立進行的模組繼續執行。需求變更須列明變更項目、費用、日期及驗收案例，經雙方確認後納入；不以聊天提案直接擴充簽署範圍。'))

page('十一 簽署與里程碑確認',
 p('雙方確認本文件 F01 至 F16 功能、A01 至 A16 驗收案例、交付範圍、規則確認附件及填妥的付款／時程內容，作為本專案報價與執行附件。下列簽名或用印由雙方授權代表完成。'),
 h('甲方 委託方'),
 p('公司或姓名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('統一編號或識別資料：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('代表人或授權簽署人：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('聯絡人及聯絡方式：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('簽章：　　　　　　　　　　　　　　　　　　日期：＿＿年＿＿月＿＿日'),
 h('乙方 承作方'),
 p('公司或姓名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('統一編號或識別資料：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('代表人或授權簽署人：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('聯絡人及聯絡方式：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿'),
 p('簽章：　　　　　　　　　　　　　　　　　　日期：＿＿年＿＿月＿＿日'),
 h('後續里程碑簽認紀錄'),
 table(['紀錄','完成日期與交付版本','甲方確認','乙方確認'],[
 ('M1 範圍與附件','＿＿＿＿＿＿＿＿','＿＿＿＿','＿＿＿＿'),
 ('M2 測試版交付','＿＿＿＿＿＿＿＿','＿＿＿＿','＿＿＿＿'),
 ('M3 驗收與移交','＿＿＿＿＿＿＿＿','＿＿＿＿','＿＿＿＿'),
 ],[1.5,2.6,1.5,1.5]),
 p('驗收修正清單或變更單編號：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿。本頁里程碑簽認供執行時使用，不代表簽署當日已交付程式或完成真實金流串接。'))

# Diagrams are deterministic vector drawings; no card/production data is used.
pdfmetrics.registerFont(TTFont('JH','C:/Windows/Fonts/msjh.ttc',subfontIndex=0))
pdfmetrics.registerFont(TTFont('JHB','C:/Windows/Fonts/msjhbd.ttc',subfontIndex=0))
poppler=Path('C:/Users/xd112/.cache/codex-runtimes/codex-primary-runtime/dependencies/native/poppler/Library/bin/pdftoppm.exe')
def diagram(name,labels,caption):
 out=TMP/f'{name}.pdf';c=canvas.Canvas(str(out),pagesize=(540,215))
 positions=[(8,137),(190,137),(372,137),(372,43),(190,43),(8,43)]
 for i,((x,y),(title,detail)) in enumerate(zip(positions,labels)):
  c.setFillColor(HexColor('#EDF3F8' if i<4 else '#F0F3F2'));c.setStrokeColor(HexColor('#9EADB7'))
  c.roundRect(x,y,160,61,6,fill=1,stroke=1)
  c.setFillColor(HexColor('#172D3D'));c.setFont('JHB',11);c.drawCentredString(x+80,y+39,title)
  c.setFont('JH',9)
  for k,line in enumerate(detail):c.drawCentredString(x+80,y+22-k*13,line)
 def arrow(x1,y1,x2,y2):
  c.setStrokeColor(HexColor('#5E7486'));c.setLineWidth(1);c.line(x1,y1,x2,y2)
  import math
  a=math.atan2(y2-y1,x2-x1)
  for t in [-.48,.48]:c.line(x2,y2,x2-7*math.cos(a+t),y2-7*math.sin(a+t))
 arrow(168,167,190,167);arrow(350,167,372,167);arrow(452,137,452,104)
 arrow(372,73,350,73);arrow(190,73,168,73)
 c.setFont('JH',9);c.setFillColor(HexColor('#425562'));c.drawCentredString(270,15,caption)
 c.save();subprocess.run([str(poppler),'-singlefile','-r','180','-png',str(out),str(TMP/name)],check=True,capture_output=True)
diagram('payment',[
 ('包網正式建單',['原始金額與玩家識別碼','回平台單號及收銀台 URL']),
 ('玩家選渠道',['同單補匯率與費率','確認含玩家費的實刷金額']),
 ('上游付款頁',['占用各層額度後送出','由 Fiuu 處理卡片與驗證']),
 ('上游結果',['驗證通知或定時回查','未知保留 失敗不改成功']),
 ('平台同步通知',['按原平台單更新結果','通知包網並防重送入帳']),
 ('包網上分',['包網自行依原始金額上分','平台保留訂單與通知紀錄'])],
 '未選渠道逾期或無可用渠道：平台失效並通知包網；不當成上游付款失敗')
diagram('finance',[
 ('付款結果已核對',['尚未直接變成可下發','等候請款及實際款項']),
 ('財務人工對帳',['確認請款及到款','逐單關聯費用與憑證']),
 ('選單並換算 USDT',['刷卡或實際入款幣別','依原單計算各方份額']),
 ('商戶或代理申請',['輸入本次金額與地址','申請送出立即占用']),
 ('客服與財務核對',['依權限確認下發單','實際轉帳由外部財務執行']),
 ('回填付款與查帳',['記錄結果及憑證','歷史可追溯且不重複動用'])],
 '凍結或未符合財務資格的款項不可下發；取消、拒付及轉帳異常按確認附件處理')

DOC=Document()
DOC.core_properties.title='信用卡代收平台功能範圍暨驗收簽署書'
DOC.core_properties.subject='第一階段功能 交付驗收 付款節點 簽署附件'
DOC.core_properties.author='專案團隊'
for name in ['Normal','Title','Subtitle','Heading 1','Heading 2','Header','Footer']:
 s=DOC.styles[name];s.font.name=FONT;s.font.color.rgb=RGBColor(0,0,0)
 s.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),FONT)
 for border in s.element.xpath('./w:pPr/w:pBdr'):border.getparent().remove(border)
DOC.styles['Normal'].font.size=Pt(11)
DOC.styles['Normal'].paragraph_format.line_spacing=1.10
DOC.styles['Normal'].paragraph_format.space_after=Pt(5)
for n,size in [('Title',22),('Heading 1',17),('Heading 2',12)]:
 DOC.styles[n].font.size=Pt(size);DOC.styles[n].font.bold=True
 DOC.styles[n].paragraph_format.space_after=Pt(9)
 DOC.styles[n].paragraph_format.space_before=Pt(8)
 DOC.styles[n].paragraph_format.keep_with_next=True
sec=DOC.sections[0];sec.page_width=Inches(8.5);sec.page_height=Inches(11)
sec.top_margin=sec.bottom_margin=Inches(.63)
sec.left_margin=sec.right_margin=Inches(.7)
sec.header_distance=sec.footer_distance=Inches(.23)
header=sec.header.paragraphs[0];header.text='信用卡代收平台　功能範圍與驗收附件'
header.style='Header';header.runs[0].font.size=Pt(8)
footer=sec.footer.paragraphs[0];footer.alignment=WD_ALIGN_PARAGRAPH.RIGHT
footer.add_run('v1.0　2026-11-26　｜　第 ')
f=OxmlElement('w:fldSimple');f.set(qn('w:instr'),'PAGE');footer._p.append(f)
footer.add_run(' 頁')
for run in footer.runs:run.font.size=Pt(8)

def setfont(run,size=11,bold=False,color='000000'):
 run.font.name=FONT;run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),FONT)
 run.font.size=Pt(size);run.bold=bold;run.font.color.rgb=RGBColor.from_string(color)

def addtable(headers,rows,widths):
 t=DOC.add_table(rows=1,cols=len(headers));t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
 borders=OxmlElement('w:tblBorders')
 for side in ['top','left','bottom','right','insideH','insideV']:
  b=OxmlElement('w:'+side);b.set(qn('w:val'),'single');b.set(qn('w:sz'),'4');b.set(qn('w:color'),'D9D9D9');borders.append(b)
 t._tbl.tblPr.append(borders)
 for c,w in zip(t.columns,widths):c.width=Inches(w)
 for ri,rowdata in enumerate([headers]+rows):
  row=t.rows[0] if ri==0 else t.add_row()
  nr=OxmlElement('w:cantSplit');row._tr.get_or_add_trPr().append(nr)
  if ri==0:
   rep=OxmlElement('w:tblHeader');row._tr.get_or_add_trPr().append(rep)
  for ci,(cell,txt,w) in enumerate(zip(row.cells,rowdata,widths)):
   cell.width=Inches(w);cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
   pr=cell._tc.get_or_add_tcPr();shade=OxmlElement('w:shd');shade.set(qn('w:fill'),'263D52' if ri==0 else ('F3F6F8' if ri%2==0 else 'FFFFFF'));pr.append(shade)
   mar=OxmlElement('w:tcMar')
   for side in ['top','left','bottom','right']:
    e=OxmlElement('w:'+side);e.set(qn('w:w'),'65');e.set(qn('w:type'),'dxa');mar.append(e)
   pr.append(mar)
   para=cell.paragraphs[0];para.paragraph_format.space_after=Pt(1);para.paragraph_format.space_before=Pt(1);para.paragraph_format.line_spacing=1.08
   if ci==0 and widths[0]<.8:para.alignment=WD_ALIGN_PARAGRAPH.CENTER
   setfont(para.add_run(str(txt)),10,ri==0,'FFFFFF' if ri==0 else '000000')
 gap=DOC.add_paragraph();gap.paragraph_format.space_after=Pt(4);gap.paragraph_format.line_spacing=Pt(1);gap.add_run().font.size=Pt(1)

md=['# 信用卡代收平台功能範圍暨驗收簽署書',f'版本 v1.0　日期 {DATE}','']
for i,(title,blocks) in enumerate(PAGES):
 head=DOC.add_heading(title,0 if i==0 else 1)
 if i:head.paragraph_format.page_break_before=True
 if i:md+=['## '+title,'']
 for typ,value in blocks:
  if typ=='p':DOC.add_paragraph(value);md += [value,'']
  elif typ=='h':DOC.add_heading(value,2);md += ['### '+value,'']
  elif typ=='bullets':
   for txt in value:
    para=DOC.add_paragraph();para.paragraph_format.left_indent=Inches(.13);para.paragraph_format.first_line_indent=Inches(-.13);para.add_run('• '+txt)
    md+=['- '+txt]
   md+=['']
  elif typ=='table':
   headers,rows,widths=value;addtable(headers,rows,widths)
   md+=['| '+' | '.join(headers)+' |','| '+' | '.join(['---']*len(headers))+' |']
   md+=['| '+' | '.join(map(str,row))+' |' for row in rows];md+=['']
  elif typ=='eq':
   para=DOC.add_paragraph();para.paragraph_format.space_after=Pt(3)
   math=OxmlElement('m:oMath');mr=OxmlElement('m:r');mt=OxmlElement('m:t');mt.text=value;mr.append(mt);math.append(mr);para._p.append(math)
   md+=[value,'']
  elif typ=='figure':
   name,caption=value;para=DOC.add_paragraph();para.alignment=WD_ALIGN_PARAGRAPH.CENTER
   run=para.add_run();inline=run.add_picture(str(TMP/f'{name}.png'),width=Inches(6.80));inline._inline.docPr.set('descr',caption)
   cap=DOC.add_paragraph(caption);cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
   for run in cap.runs:run.font.size=Pt(9)
   if name=='payment':
    md+=['```mermaid','flowchart LR',' A[包網正式建單] --> B[回單號與收銀台 URL]',' B --> C[玩家選渠道並確認費率金額]',' C --> D[補原單並占用額度]',' D --> E[Fiuu 付款頁]',' E --> F[有效通知或回查]',' F --> G[平台通知包網上分]',' B --> H[未選逾期或無渠道則平台失效]','```','']
   else:
    md+=['```mermaid','flowchart LR',' A[付款核對] --> B[人工請款對帳及到款確認]',' B --> C[逐單分潤換 U 歸戶]',' C --> D[商戶或代理申請立即占用]',' D --> E[客服財務確認]',' E --> F[外部財務轉帳及紀錄]','```','']
DOC.save(DOCX)
SOURCE.write_text('\n'.join(md)+'\n',encoding='utf-8')
# Check the money model with decimal arithmetic, not binary float.
b=D(2000);bf=b*D('.005')+1;c=b+bf;uc=c*D('.03')+4;m=b-(b*D('.05')+4);g=c-uc-m
assert (bf,c,uc,m,g)==(D(11),D(2011),D('64.33'),D(1896),D('50.67'))
assert b-(b*D('.06')+6)==1874
assert (b*D('.06')+6)-(b*D('.05')+4)==22
assert m/D(30)==D('63.2') and g/D(30)==D('1.689')
assert m*D('.14')/D('4.2')==D('63.2') and g*D('.14')/D('4.2')==D('1.689')
print(json.dumps({'docx':str(DOCX),'pdf_expected':str(PDF),'source':str(SOURCE),'planned_pages':len(PAGES)},ensure_ascii=True))
