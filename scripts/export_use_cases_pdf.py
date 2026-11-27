"""Build the project use-case review PDF with embedded CJK fonts and vector diagrams."""
from pathlib import Path
import math
from html import escape

from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor, Color, white
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import Paragraph, Table, TableStyle
from reportlab.lib.styles import ParagraphStyle

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'output' / 'pdf' / '支付平台_使用案例與流程_檢閱版_2026-11-23.pdf'
OUT.parent.mkdir(parents=True, exist_ok=True)
pdfmetrics.registerFont(TTFont('JH', 'C:/Windows/Fonts/msjh.ttc', subfontIndex=0))
pdfmetrics.registerFont(TTFont('JHB', 'C:/Windows/Fonts/msjhbd.ttc', subfontIndex=0))
W, H = landscape(A4)
NAVY = HexColor('#17324D')
INK = HexColor('#263C50')
MUTED = HexColor('#617587')
BLUE = HexColor('#EAF3FA')
TEAL = HexColor('#087F8C')
AMBER = HexColor('#A66008')
GOLD = HexColor('#FFF3DC')
GRAY = HexColor('#F0F3F6')
LINE = HexColor('#CBD8E2')
RED = HexColor('#A8423E')
PALE_RED = HexColor('#FCEFEA')
C = canvas.Canvas(str(OUT), pagesize=(W, H))
C.setTitle('支付平台｜使用案例與流程檢閱版｜2026-11-23')
C.setAuthor('信用卡代收與代理結算平台專案')
C.setSubject('12 個使用案例、7 張向量圖、確認規則與未決節點；尚未實作')
PAGE = 0


def para(text, x, top, width, size=10, color=INK, bold=False, leading=None):
    style = ParagraphStyle('p', fontName='JHB' if bold else 'JH', fontSize=size,
                           leading=leading or size * 1.55, textColor=color, wordWrap='CJK')
    p = Paragraph(escape(text).replace('\n', '<br/>'), style)
    _, height = p.wrap(width, H)
    p.drawOn(C, x, H-top-height)
    return height


def line(points, color=LINE, dashed=False, arrow=False):
    C.saveState()
    C.setStrokeColor(color)
    C.setFillColor(color)
    C.setLineWidth(1.1)
    if dashed:
        C.setDash(4, 3)
    p = C.beginPath()
    p.moveTo(points[0][0], H-points[0][1])
    for x, y in points[1:]:
        p.lineTo(x, H-y)
    C.drawPath(p)
    if arrow:
        x0, y0 = points[-2]
        x1, y1 = points[-1]
        dx, dy = x1-x0, y1-y0
        d = math.hypot(dx, dy)
        ux, uy = dx/d, dy/d
        q = C.beginPath()
        q.moveTo(x1, H-y1)
        q.lineTo(x1-7*ux+3*uy, H-(y1-7*uy-3*ux))
        q.lineTo(x1-7*ux-3*uy, H-(y1-7*uy+3*ux))
        q.close()
        C.drawPath(q, fill=1, stroke=0)
    C.restoreState()


def base(title, subtitle, section):
    global PAGE
    PAGE += 1
    C.setFillColor(white)
    C.rect(0, 0, W, H, fill=1, stroke=0)
    C.setFillColor(TEAL)
    C.rect(0, H-8, W, 8, fill=1, stroke=0)
    para('CREDIT PAYMENT PLATFORM  /  USE CASE REVIEW', 38, 21, 600, 8, MUTED)
    para(title, 38, 42, W-76, 22, NAVY, True, 28)
    para(subtitle, 39, 77, W-78, 9.3, MUTED, leading=14)
    line([(38, 552), (W-38, 552)])
    para('2026-11-23  |  檢閱版 v0.2  |  ' + section, 38, 561, 620, 8, MUTED)
    para(f'{PAGE:02d} / 10', W-88, 560, 55, 9, MUTED)


def end():
    C.showPage()


def note(label, text, top=491, pending=False):
    C.setFillColor(GOLD if pending else GRAY)
    C.roundRect(38, H-top-48, W-76, 48, 6, stroke=0, fill=1)
    para(label, 49, top+8, 78, 9, AMBER if pending else TEAL, True)
    para(text, 128, top+7, W-179, 9, INK, leading=13)


def table(headers, rows, widths, top=115, font=9, row_heights=None):
    style = ParagraphStyle('cell', fontName='JH', fontSize=font, leading=font*1.48,
                           textColor=INK, wordWrap='CJK')
    headstyle = ParagraphStyle('head', parent=style, fontName='JHB', textColor=white)
    data = [[Paragraph(escape(t), headstyle) for t in headers]]
    data += [[Paragraph(escape(str(t)).replace('\n','<br/>'), style) for t in row] for row in rows]
    t = Table(data, colWidths=widths, rowHeights=row_heights)
    t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),NAVY),
        ('VALIGN',(0,0),(-1,-1),'TOP'),
        ('LEFTPADDING',(0,0),(-1,-1),9),
        ('RIGHTPADDING',(0,0),(-1,-1),9),
        ('TOPPADDING',(0,0),(-1,-1),7),
        ('BOTTOMPADDING',(0,0),(-1,-1),7),
        ('ROWBACKGROUNDS',(0,1),(-1,-1),[white, GRAY]),
        ('LINEBELOW',(0,0),(-1,0),0.8,NAVY),
        ('LINEBELOW',(0,1),(-1,-1),0.35,LINE),
    ]))
    _, ht = t.wrap(W-76, H)
    assert top+ht < 545, (PAGE, top+ht)
    t.drawOn(C, 38, H-top-ht)
    return top+ht


def node(x, top, text, kind='normal', width=190, height=46):
    return dict(x=x, top=top, text=text, kind=kind, width=width, height=height)


def port(n, side):
    x,y,w,h=n['x'],n['top'],n['width'],n['height']
    return {'t':(x+w/2,y),'b':(x+w/2,y+h),'l':(x,y+h/2),'r':(x+w,y+h/2)}[side]


def draw_node(n):
    x,y,w,h=n['x'],n['top'],n['width'],n['height']
    kind=n['kind']
    fill = GOLD if kind=='pending' else GRAY if kind=='external' else PALE_RED if kind=='stop' else BLUE
    stroke = AMBER if kind=='pending' else RED if kind=='stop' else MUTED if kind=='external' else TEAL
    C.setFillColor(fill)
    C.setStrokeColor(stroke)
    C.setLineWidth(1)
    if kind=='decision':
        # Clipped-corner decision box preserves readable CJK labels at print size.
        p=C.beginPath()
        for i,(px,py) in enumerate([(x+13,y),(x+w-13,y),(x+w,y+h/2),(x+w-13,y+h),(x+13,y+h),(x,y+h/2)]):
            if i==0: p.moveTo(px,H-py)
            else: p.lineTo(px,H-py)
        p.close()
        C.drawPath(p,fill=1,stroke=1)
    else:
        C.roundRect(x,H-y-h,w,h,7,fill=1,stroke=1)
    size=10
    lines=n['text'].count('\n')+1
    para(n['text'],x+12,y+(h-lines*14)/2-1,w-24,size,INK,kind=='decision',14)


def graph(nodes, edges, labels=()):
    for e in edges:
        a,sidea,b,sideb,*middle=e
        pts=[port(nodes[a],sidea)]
        if middle: pts += middle[0]
        pts += [port(nodes[b],sideb)]
        line(pts,MUTED,arrow=True)
    for n in nodes.values(): draw_node(n)
    for text,x,y in labels:
        C.setFillColor(white)
        sw=pdfmetrics.stringWidth(text,'JHB',9)
        C.rect(x-3,H-y-14,sw+6,16,fill=1,stroke=0)
        para(text,x,y,sw+3,9,TEAL,True,12)


# 01: review dashboard.
base('支付平台｜使用案例與流程檢閱', '以角色目標檢查系統邊界、付款、財務結款、USDT 歸戶及下發。', '檢閱入口')
cards=[('12','使用案例'),('7','角色總覽與流程圖'),('規格階段','尚未開始程式實作')]
for i,(big,small) in enumerate(cards):
    x=38+i*260
    C.setFillColor(GRAY)
    C.roundRect(x,H-185,246,77,8,fill=1,stroke=0)
    para(big,x+15,118,215,23,NAVY,True,28)
    para(small,x+15,156,215,10,MUTED)
para('這一版已確認',38,210,360,14,TEAL,True)
para('• 僅做玩家信用卡入金，以及商戶／代理 USDT 下發。\n• 各層費用＝計費金額 × 百分比＋單筆固定費；沒有最低手續費。\n• 先選渠道及確認幣別匯率，再正式建單。\n• 請款與對帳由財務人工處理，兩位小數金額供玩家確認。\n• 佣金逐單計算，下發確認由財務負責，轉帳在系統外。',38,239,365,10.2,leading=20)
para('本輪僅兩項主流程待討論',435,210,360,14,AMBER,True)
para('• R05：信用卡端事後通知取消交易。\n• R06：拒付追回的金額與帳務流程。\n\n其餘 API 欄位、進位、USDT 精度及財務內部分工，保留實作查證；不自行視為已確認。',435,239,365,10.2,leading=20)
para('如何讀圖',38,377,200,13,NAVY,True)
para('藍色節點：已確認主流程　　灰色節點：外部作業　　橘色節點：待確認細則\n本文件的「已確認」是需求決策狀態，不代表功能已完成或已上線。',38,405,W-76,10.5,leading=19)
note('版本依據','已依 2026-11-23 的 R01–R06 回覆更新。橘色區分主流程待討論與實作查證；確認規則不代表功能已上線。')
end()

# 02: grouped use-case associations, showing all 12 use cases without crossed lines.
base('角色 × 使用案例總覽', '按業務領域整理角色與功能；每項參與角色見下一頁。實際操作依既有帳號權限。', '圖 01｜使用案例總覽')
groups=[
    ('付款與查詢','玩家／包網／上游', [('UC03','建單與確認付款'),('UC04','結果同步與查單'),('UC08','訂單與帳表查詢')]),
    ('財務與下發','商戶／代理／財務／客服',[('UC05','結款與 USDT 歸戶'),('UC06','商戶下發申請'),('UC07','代理佣金及下發')]),
    ('營運與例外','總控／客服／財務／代理',[('UC01','開戶與渠道配置'),('UC02','調價、停用與恢復'),('UC09','異常查單與補通知'),('UC10','爭議凍結與追回'),('UC11','每日匯率設定'),('UC12','商戶 TG 群組設定')]),
]
for i,(title,actors,cases) in enumerate(groups):
    x=38+i*260
    C.setStrokeColor(LINE); C.setFillColor(white)
    C.roundRect(x,H-464,246,350,8,fill=1,stroke=1)
    para(title,x+14,125,218,13,NAVY,True)
    para(actors,x+14,151,218,9,MUTED)
    start=190
    for j,(code,title2) in enumerate(cases):
        y=start+j*42
        C.setFillColor(BLUE); C.setStrokeColor(TEAL)
        C.roundRect(x+17,H-y-32,212,32,16,fill=1,stroke=1)
        para(code+'  '+title2,x+29,y+7,190,9.3,INK)
note('角色邊界','代理可管理名下商戶與報價，不能開關渠道。收卡與 3DS 在上游；USDT 轉帳在系統外。UC12 細節仍為草案。')
end()

# 03: succinct case register, complements the diagrams.
base('使用案例清單與完成條件', '核對每個角色要完成的目標；此表是規格狀態，不是開發完成度。', '使用案例登錄表')
rows=[
('UC01','開戶與渠道配置','總控／客服／代理','取得建單幣別、API 身分、歸屬、渠道及報價。'),
('UC02','調價、停用與恢復','總控／客服／代理','各層人工調整；符合基準後逐一恢復渠道。'),
('UC03','建單與確認付款','玩家／包網／上游','先選渠道及確認幣別匯率與兩位小數金額，再建單刷卡。'),
('UC04','結果同步與查單','平台／包網／上游','核實付款結果並可靠通知，包網僅上分一次。'),
('UC05','結款與 USDT 歸戶','財務','已請款、已到款且人工確認後，記錄各方份額。'),
('UC06','商戶下發申請','商戶／客服／外部財務','送出立即占用，確認後人工轉帳並記錄結果。'),
('UC07','代理佣金及下發','代理／外部財務','佣金逐單計算；符合資格後申請，由財務確認。'),
('UC08','訂單與帳表查詢','商戶／代理／財務','依資料範圍查訂單、費用及餘額，不揭露玩家費。'),
('UC09','異常查單與補通知','有權限客服','保留證據，確認成功或補通知，避免重複入帳。'),
('UC10','爭議凍結與追回','客服／財務／上游','涉案款凍結；上游要求追回時依原單扣回。'),
('UC11','每日匯率設定','有權限財務','每日固定設定；日後計算須引用當筆對玩家匯率。'),
('UC12','商戶 TG 群組設定','有權限平台人員','設定商戶群組；通知種類及限速仍為草案。'),
]
table(['編號','使用案例','參與角色','完成結果／狀態'],rows,[55,155,157,W-76-367],top=109,font=8.8)
end()

X=[48,326,604]
Y=[115,194,273,352,431]

# 04: configuration.
base('UC01｜開戶與渠道配置', '目標：讓直屬或代理名下商戶取得可用渠道與合法報價。', '圖 02｜開戶配置')
n={
'A':node(X[0],Y[0],'總控建立渠道\n技術資料、幣別與成本'),
'B':node(X[1],Y[0],'商戶直屬總部\n或隸屬單一代理？','decision'),
'C':node(X[2],Y[0],'建立直屬商戶\n建單幣別與 API 身分'),
'D':node(X[1],Y[1],'總控建立代理\n配渠道與代理成本報價'),
'E':node(X[1],Y[2],'建立代理名下商戶\n只能選代理獲配渠道'),
'F':node(X[2],Y[2],'逐渠道設定商戶報價\n玩家費另依權限設定'),
'G':node(X[2],Y[3],'百分比及固定費\n均符合上層基準？','decision'),
'H':node(X[1],Y[3],'儲存設定\n保留操作紀錄'),
'I':node(X[0],Y[3],'有權限總部人員\n操作總開關及商戶開關'),
'J':node(X[0],Y[1],'初次啟用的完整\n操作銜接仍待確認','pending'),
}
graph(n,[('A','r','B','l'),('B','r','C','l'),('B','b','D','t'),('D','b','E','t'),('E','r','F','l'),('C','b','F','t'),('F','b','G','t'),('G','l','H','r'),('H','l','I','r'),('G','r','F','r',[(814,375),(814,296)])], [('直屬',542,116),('代理',430,166),('符合',546,357),('修正',784,328)])
note('檢閱重點','兩項加價均不可為負，代理不能操作渠道開關。只有百分比＋固定費；新增／修改設定與重新開啟均須檢查報價。',pending=True)
end()

# 05: repricing.
base('UC02｜渠道調價與恢復', '目標：先停止受影響的新交易，再人工調價並逐一恢復。', '圖 03｜渠道調價')
n={
'A':node(X[0],Y[0],'上游成本調整\n需更新對應報價'),
'B':node(X[1],Y[0],'關閉該渠道總開關\n必要時一鍵關閉全部'),
'C':node(X[2],Y[0],'商戶對應開關\n連動關閉'),
'D':node(X[2],Y[1],'通知受影響商戶／代理'),
'E':node(X[1],Y[1],'人工調整上游成本\n與總部報價'),
'F':node(X[0],Y[1],'人工修改商戶報價\n代理商戶由代理報價'),
'G':node(X[0],Y[2],'各層百分比與固定費\n均符合基準？','decision'),
'H':node(X[1],Y[2],'逐渠道手動開啟\n總開關'),
'I':node(X[2],Y[2],'逐一手動開啟\n已修正的商戶渠道'),
'J':node(X[0],Y[3],'已送上游：繼續處理\n未送舊單：失效重提'),
'K':node(X[1],Y[3],'上層改價不自動\n連動下層報價'),
'L':node(X[2],Y[3],'總開關開啟不自動\n恢復商戶開關'),
}
graph(n,[('A','r','B','l'),('B','r','C','l'),('C','b','D','t'),('D','l','E','r'),('E','l','F','r'),('F','b','G','t'),('G','r','H','l'),('H','r','I','l'),('G','l','F','l',[(29,296),(29,217)])],[('符合',263,278),('修正',30,251)])
note('已確認','不設費率核准或系統內開關申請。客服按權限操作開關；所有修改與恢復操作須可追溯。')
end()

# 06: deposits.
base('UC03／UC04｜玩家入金與包網上分', '目標：玩家完成付款，包網取得可信結果後依原始訂單金額上分。', '圖 04｜入金與結果同步')
n={
'A':node(X[0],Y[0],'包網／玩家先選渠道\n尚未成立正式訂單','external'),
'B':node(X[1],Y[0],'確認幣別、匯率與外加費\n兩位小數金額供玩家決定'),
'C':node(X[2],Y[0],'玩家確認後正式建單\n保存渠道、費率及歸屬'),
'D':node(X[2],Y[1],'送上游前\n渠道與訂單有效？','decision'),
'E':node(X[1],Y[1],'阻止送單\n通知包網重新提單','stop'),
'F':node(X[2],Y[2],'記錄付款嘗試\n導向 Fiuu 付款頁'),
'G':node(X[1],Y[2],'上游輸入卡片資料\n完成刷卡與 3DS','external'),
'H':node(X[0],Y[2],'平台接收通知\n或定時回查'),
'I':node(X[0],Y[3],'核實付款結果','decision'),
'J':node(X[1],Y[3],'記錄成功，只入帳一次\n簽署成功通知給包網'),
'K':node(X[2],Y[3],'包網依原始金額上分\n重複通知不重複上分','external'),
'L':node(X[0],Y[4],'保存並通知失敗\n後續有效成功可更正'),
'M':node(X[1],Y[4],'未知或資料不一致\n保留待查／客服查核','pending'),
}
graph(n,[('A','r','B','l'),('B','r','C','l'),('C','b','D','t'),('D','l','E','r'),('D','b','F','t'),('F','l','G','r'),('G','l','H','r'),('H','b','I','t'),('I','r','J','l'),('J','r','K','l'),('I','b','L','t'),('I','r','M','t',[(282,375),(282,412),(421,412)])],[('無效',548,200),('有效',704,246),('成功',261,353),('失敗',99,405),('未知／不一致',289,389)])
note('實作查證','付款可用 API／有效通知核對；欄位與進位方式待串接核對。完成請款及結算報表由財務人工處理，不依返回頁判定。',pending=True)
end()

# 07: finance reconciliation and accounting.
base('UC05｜財務結款與 USDT 歸戶', '目標：把已實際收到且核對完成的款項，依原訂單報價歸入各方帳本。', '圖 05｜結款與歸戶')
n={
'A':node(X[0],Y[0],'財務人工處理完成請款\n取得上游結算明細','external'),
'B':node(X[1],Y[0],'對應訂單及批次\n核對費用、幣別與匯率'),
'C':node(X[2],Y[0],'財務人工對帳\n核對銀行實際入款'),
'D':node(X[2],Y[1],'已請款、已到款\n且核對完成？','decision'),
'E':node(X[1],Y[1],'保持未具歸戶資格\n保留差額與待查紀錄'),
'F':node(X[2],Y[2],'有權限人員\n人工確認結款'),
'G':node(X[1],Y[2],'無爭議凍結\n且尚未歸戶？','decision'),
'H':node(X[0],Y[1],'排除該筆\n不得重複歸戶或入帳'),
'I':node(X[0],Y[2],'選刷卡或實際入款幣別\n作為轉 U 基礎'),
'J':node(X[0],Y[3],'逐單算商戶、代理份額\n公司取得剩餘款'),
'K':node(X[1],Y[3],'同幣別分組\n設定批次 USDT 匯率'),
'L':node(X[2],Y[3],'確認批次、記錄歸戶\n保留逐單換算與分配'),
}
graph(n,[('A','r','B','l'),('B','r','C','l'),('C','b','D','t'),('D','l','E','r'),('D','b','F','t'),('F','l','G','r'),('G','l','I','r'),('G','t','H','r',[(421,251),(261,251),(261,217)]),('I','b','J','t'),('J','r','K','l'),('K','r','L','l')],[('否',550,201),('是',705,248),('符合',266,277),('不符合',310,235)])
note('兩條路徑','刷卡幣別用當單對玩家匯率；實際入款幣別再取該單對應匯率。財務輸入 USDT 換算資料；欄位、進位及 USDT 精度列實作核對。')
end()

# 08: payout; unresolved approval path visibly amber.
base('UC06／UC07｜商戶與代理下發', '目標：申請自身符合資格的 USDT，經確認後交額外財務人工轉帳。', '圖 06｜申請與下發')
n={
'A':node(X[0],Y[0],'商戶：可下發 USDT\n代理：符合資格的佣金'),
'B':node(X[1],Y[0],'輸入 USDT 金額\n及本次收款地址'),
'C':node(X[2],Y[0],'自身合資格\n可用餘額足夠？','decision'),
'D':node(X[1],Y[1],'不足：不成立超額申請','stop'),
'E':node(X[2],Y[1],'送出申請\n立即占用餘額'),
'F':node(X[2],Y[2],'商戶保留客服確認關卡\n下發確認由財務負責'),
'G':node(X[1],Y[2],'付款前檢查\n占用及凍結狀態'),
'H':node(X[0],Y[2],'額外財務人員\n在系統外人工轉 USDT','external'),
'I':node(X[0],Y[3],'外部付款結果\n已核實完成？','decision'),
'J':node(X[1],Y[3],'回填結果及付款證明\n財務內部分工列實作核對','pending'),
'K':node(X[2],Y[3],'更新已下發紀錄\n核對代理佣金資格'),
'L':node(X[0],Y[4],'未完成／結果未知\n記錄待處理','pending'),
'M':node(X[2],Y[4],'下發申請結果未知\n占用處理列實作核對','pending'),
}
graph(n,[('A','r','B','l'),('B','r','C','l'),('C','b','E','t'),('C','l','D','t',[(559,138),(559,177),(421,177)]),('E','b','F','t'),('F','l','G','r'),('G','l','H','r'),('H','b','I','t'),('I','r','J','l'),('J','r','K','l'),('I','b','L','t')],[('足夠',706,166),('不足',475,163),('已完成',261,357),('尚未完成',82,405)])
note('資格限制','佣金逐單計算，仍須符合商戶款已下發及無凍結限制。R05 是信用卡端事後取消交易，不是撤回本圖 USDT 下發申請。',pending=True)
end()

# 09: support and disputes.
base('UC09／UC10｜客服異常與爭議處理', '目標：保留可靠付款結果，限制涉案款項，並依原單追溯後續扣回。', '圖 07｜異常與爭議')
n={
'A':node(X[0],Y[0],'付款結果未知\n依各方單號查單'),
'B':node(X[1],Y[0],'成功後收到\n普通失敗通知'),
'C':node(X[2],Y[0],'收到爭議或\n上游追回通知'),
'D':node(X[0],Y[1],'核對上游資料與證據\n未知時保留待查'),
'E':node(X[1],Y[1],'保留付款成功\n記錄衝突並 TG 提醒'),
'F':node(X[2],Y[1],'關聯原訂單\n保存問題原因'),
'G':node(X[0],Y[2],'查明成功後依權限確認\n只入帳一次並補通知'),
'H':node(X[1],Y[2],'失敗後有效成功通知\n可更正成功並補通知'),
'I':node(X[2],Y[2],'凍結涉案未下發款\n及未結算代理佣金'),
'J':node(X[2],Y[3],'上游確認要求追回？','decision'),
'K':node(X[1],Y[3],'依原單向原商戶扣回\n保留調整，不刪改原單'),
'L':node(X[0],Y[3],'扣回金額、匯率\n與不足額政策待定','pending'),
'M':node(X[2],Y[4],'未確認追回：待案件結果\n解凍依據與權限待定','pending'),
'N':node(X[0],Y[4],'R05：信用卡端事後取消\n取消後帳務流程待討論','pending'),
}
graph(n,[('A','b','D','t'),('B','b','E','t'),('C','b','F','t'),('D','b','G','t'),('H','l','G','r'),('F','b','I','t'),('I','b','J','t'),('J','l','K','r'),('K','l','L','r'),('J','b','M','t')],[('確認追回',523,356),('未確認',703,406)])
note('已確認邊界','成功不轉普通失敗。單筆爭議不凍結其他正常訂單；已下發金額不能再列作可凍結款。一般退款細節尚未展開。')
end()

# 10: decision review checklist.
base('本次檢閱｜回覆結果與剩餘議題', '2026-11-23 已回覆 R01–R06；主流程只剩取消及拒付兩項，技術細節另列實作查證。', '檢閱清單')
rows=[
('R01','上游／財務','付款由 API／有效通知核對；完成請款及結算報表對帳由財務人工處理。','方向已確認'),
('R02','業主／工程師','先選渠道，確認幣別、匯率及金額，玩家決定後才建立正式訂單。','已確認'),
('R03','財務／工程師','建單換算兩位小數；選刷卡幣別用當單玩家匯率，選入款幣別再取本單對應匯率；財務輸入 USDT 換算資料。','方向已確認'),
('R04','財務／營運','下發相關確認由財務負責；內部覆核、回填與證明欄位列實作核對。','責任已確認'),
('R05','財務／業主','信用卡端隔一段時間才通知取消，當時已確認需取消；取消後狀態、款項及佣金如何調整？','待討論'),
('R06','財務／業主','佣金依每筆訂單計算已確認；拒付追回的金額、幣別、匯率與不足額處理仍待討論。','拒付待討論'),
]
bottom=table(['編號','建議討論窗口','要確認的規則','目前狀態'],rows,[49,125,W-76-244,70],top=110,font=10)
para('檢閱記錄',38,bottom+22,150,13,NAVY,True)
para('檢閱人：________________　　日期：________________\n本次需修改的編號／補充：________________________________________________________\n____________________________________________________________________________',38,bottom+48,W-76,10.5,leading=24)
end()
C.save()
print(str(OUT))
