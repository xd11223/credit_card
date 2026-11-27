"""Create the dated project specification snapshot as an editable DOCX.

Uses the bundled Python runtime, python-docx, ReportLab, and Poppler.
The final PDF is exported from this DOCX using Word or LibreOffice for fidelity.
"""
from pathlib import Path
from decimal import Decimal as D
import subprocess
import shutil

from PIL import Image
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor, white
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
DATE = '2026-11-23'
STEM = f'信用卡代收平台專案文件_v1.3_{DATE}'
OUT = ROOT/'output/docx'/f'{STEM}.docx'
TMP = ROOT/'tmp/project-document'
TMP.mkdir(parents=True, exist_ok=True)
OUT.parent.mkdir(parents=True, exist_ok=True)
PDF_DIR = ROOT/'output/pdf'
PDF_DIR.mkdir(parents=True, exist_ok=True)
FONT = 'Microsoft JhengHei'


def make_diagrams():
    source = PDF_DIR/f'支付平台_使用案例與流程_檢閱版_{DATE}.pdf'
    if not source.is_file():
        raise FileNotFoundError('Generate the current use-case review PDF first.')
    poppler = shutil.which('pdftoppm')
    if not poppler:
        raise FileNotFoundError('pdftoppm is required')
    subprocess.run([poppler,'-f','4','-l','9','-r','210','-png',str(source),str(TMP/'flow')],check=True)
    images=[]
    for number in range(4,10):
        im=Image.open(TMP/f'flow-{number:02d}.png')
        scale=im.width/841.8897637795277
        im.crop(tuple(round(v*scale) for v in (24,103,821,482))).save(TMP/f'diagram-{number-3}.png')
        images.append(TMP/f'diagram-{number-3}.png')
    # A primary-actor association diagram. Supporting actors are described in
    # each use case; an association here does not confer account permissions.
    pdfmetrics.registerFont(TTFont('JH','C:/Windows/Fonts/msjh.ttc',subfontIndex=0))
    pdfmetrics.registerFont(TTFont('JHB','C:/Windows/Fonts/msjhbd.ttc',subfontIndex=0))
    c=canvas.Canvas(str(TMP/'use-case-associations.pdf'),pagesize=(820,450))
    navy=HexColor('#17324D'); teal=HexColor('#087F8C'); pale=HexColor('#EAF3FA'); gray=HexColor('#D9D9D9')
    def text(t,x,y,size=10,bold=False):
        c.setFillColor(navy);c.setFont('JHB' if bold else 'JH',size);c.drawString(x,y,t)
    def actor(label,x,y):
        c.setStrokeColor(navy);c.setLineWidth(1)
        c.circle(x,y+15,6);c.line(x,y+9,x,y-11);c.line(x-11,y+3,x+11,y+3)
        c.line(x,y-11,x-9,y-22);c.line(x,y-11,x+9,y-22)
        text(label,x-pdfmetrics.stringWidth(label,'JH',10)/2,y-37)
    def case(label,x,y,w=235):
        c.setFillColor(pale);c.setStrokeColor(teal);c.roundRect(x,y-17,w,34,17,fill=1,stroke=1)
        text(label,x+13,y-4,10)
    def assoc(points):
        c.setStrokeColor(HexColor('#8196A6'));p=c.beginPath();p.moveTo(*points[0])
        for point in points[1:]:p.lineTo(*point)
        c.drawPath(p)
    c.setStrokeColor(gray);c.roundRect(120,22,280,406,8,fill=0,stroke=1);c.roundRect(530,22,280,406,8,fill=0,stroke=1)
    text('平台內部操作',137,407,12,True);text('對外與付款操作',547,407,12,True)
    actors={'總控':(48,342),'客服':(48,220),'財務':(48,98),'玩家':(458,350),'包網系統':(458,260),'商戶':(458,169),'代理':(458,78)}
    cases=[('UC01 開戶與渠道配置','總控',138,370),('UC02 調價與停用恢復','客服',138,317),
           ('UC05 結款與 USDT 歸戶','財務',138,264),('UC09 異常查單與補通知','客服',138,211),
           ('UC10 爭議凍結與追回','客服',138,158),('UC11 每日匯率設定','財務',138,105),
           ('UC12 商戶 TG 群組設定','客服',138,52),('UC03 建單與確認付款','玩家',548,360),
           ('UC04 結果同步與查單','包網系統',548,290),('UC06 商戶下發申請','商戶',548,220),
           ('UC07 代理佣金與申請','代理',548,150),('UC08 訂單與帳表查詢','商戶',548,80)]
    for label,owner,x,y in cases:
        ax,ay=actors[owner];rail=(100 if x<500 else 510)+(list(actors).index(owner)%3)*4
        assoc([(ax+13,ay),(rail,ay),(rail,y),(x,y)])
    for label,x,y in [(k,*v) for k,v in actors.items()]:actor(label,x,y)
    for label,owner,x,y in cases:case(label,x,y)
    c.save()
    subprocess.run([poppler,'-singlefile','-r','210','-png',str(TMP/'use-case-associations.pdf'),str(TMP/'use-case-associations')],check=True)
    return TMP/'use-case-associations.png',images


doc=Document()
doc.core_properties.title='信用卡代收平台專案文件'
doc.core_properties.subject='系統功能 使用案例 流程圖 帳務與換匯'
doc.core_properties.author='信用卡代收平台專案'
doc.core_properties.keywords='v1.3, 2026-11-23, Use Case, 信用卡代收, USDT'

def font(run,size=None,bold=None,color='000000'):
    run.font.name=FONT
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),FONT)
    if size:run.font.size=Pt(size)
    if bold is not None:run.bold=bold
    run.font.color.rgb=RGBColor.from_string(color)

for name in ['Normal','Title','Subtitle','Heading 1','Heading 2','Heading 3','Header','Footer']:
    st=doc.styles[name];st.font.name=FONT;st.font.color.rgb=RGBColor(0,0,0)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),FONT)
    # The bundled default template carries a blue rule in the Title style.
    for border in st.element.xpath('./w:pPr/w:pBdr'):
        border.getparent().remove(border)
doc.styles['Normal'].font.size=Pt(11)
doc.styles['Normal'].paragraph_format.line_spacing=1.28
doc.styles['Normal'].paragraph_format.space_after=Pt(6)
for name,size in [('Title',24),('Subtitle',12),('Heading 1',18),('Heading 2',13),('Heading 3',11.5)]:
    st=doc.styles[name];st.font.size=Pt(size);st.font.bold=name!='Subtitle'
    st.paragraph_format.space_before=Pt(10 if name!='Title' else 0)
    st.paragraph_format.space_after=Pt(9)
    st.paragraph_format.keep_with_next=True


def setup(section,land=False):
    section.orientation=WD_ORIENT.LANDSCAPE if land else WD_ORIENT.PORTRAIT
    section.page_width=Inches(11 if land else 8.5);section.page_height=Inches(8.5 if land else 11)
    section.top_margin=Inches(.62);section.bottom_margin=Inches(.62)
    section.left_margin=Inches(.65);section.right_margin=Inches(.65)
    section.header_distance=Inches(.25);section.footer_distance=Inches(.25)

setup(doc.sections[0])
header=doc.sections[0].header.paragraphs[0]
font(header.add_run('信用卡代收與代理結算平台 專案文件'),8.5)
footer=doc.sections[0].footer.paragraphs[0];footer.alignment=WD_ALIGN_PARAGRAPH.RIGHT
font(footer.add_run('v1.3  2026-11-23　｜　第 '),8.5)
field=OxmlElement('w:fldSimple');field.set(qn('w:instr'),'PAGE');footer._p.append(field)
font(footer.add_run(' 頁'),8.5)
land=False


def page(title,landscape=False):
    global land
    if landscape!=land:
        sec=doc.add_section(WD_SECTION_START.NEW_PAGE);setup(sec,landscape);land=landscape
    else:doc.add_page_break()
    doc.add_heading(title,level=1)

def p(text,bold=False,size=None):
    a=doc.add_paragraph();font(a.add_run(text),size,bold);return a

def bullets(items):
    for item in items:
        a=doc.add_paragraph();a.paragraph_format.left_indent=Inches(.13)
        a.paragraph_format.first_line_indent=Inches(-.13)
        font(a.add_run('• '+item))

def table(headers,rows,widths=None,size=10):
    t=doc.add_table(rows=1,cols=len(headers));t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
    width=9.7 if land else 7.2
    widths=widths or [width/len(headers)]*len(headers)
    for col,w in zip(t.columns,widths):col.width=Inches(w)
    for i,h in enumerate(headers):t.rows[0].cells[i].text=h
    for row in rows:
        cells=t.add_row().cells
        for i,value in enumerate(row):cells[i].text=str(value)
    for ri,row in enumerate(t.rows):
        trpr=row._tr.get_or_add_trPr();keep=OxmlElement('w:cantSplit');trpr.append(keep)
        if ri==0:
            repeat=OxmlElement('w:tblHeader');trpr.append(repeat)
        for ci,cell in enumerate(row.cells):
            cell.width=Inches(widths[ci]);cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            pr=cell._tc.get_or_add_tcPr()
            sh=OxmlElement('w:shd');sh.set(qn('w:fill'),'17324D' if ri==0 else ('F3F6F8' if ri%2==0 else 'FFFFFF'));pr.append(sh)
            borders=OxmlElement('w:tcBorders')
            for edge in ['top','left','bottom','right']:
                el=OxmlElement('w:'+edge);el.set(qn('w:val'),'single');el.set(qn('w:sz'),'4');el.set(qn('w:color'),'D9D9D9');borders.append(el)
            pr.append(borders)
            margin=OxmlElement('w:tcMar')
            for edge,value in [('top','85'),('left','95'),('bottom','85'),('right','95')]:
                el=OxmlElement('w:'+edge);el.set(qn('w:w'),value);el.set(qn('w:type'),'dxa');margin.append(el)
            pr.append(margin)
            for a in cell.paragraphs:
                a.paragraph_format.space_after=Pt(1);a.paragraph_format.space_before=Pt(1);a.paragraph_format.line_spacing=1.12
                for r in a.runs:font(r,size,ri==0,'FFFFFF' if ri==0 else '000000')
    doc.add_paragraph().paragraph_format.space_after=Pt(0)
    return t

def formula(label,math):
    a=doc.add_paragraph();font(a.add_run(label+'　'),10.5)
    om=OxmlElement('m:oMath');mr=OxmlElement('m:r');mt=OxmlElement('m:t');mt.text=math;mr.append(mt);om.append(mr);a._p.append(om)
    a.paragraph_format.space_after=Pt(4)

def image(path,width=9.5):
    a=doc.add_paragraph();a.alignment=WD_ALIGN_PARAGRAPH.CENTER
    inline=a.add_run().add_picture(str(path),width=Inches(width))
    inline._inline.docPr.set('descr',path.stem+' 使用案例或業務流程圖')


association,flows=make_diagrams()

# 1.
doc.add_paragraph('信用卡代收平台專案文件',style='Title')
doc.add_paragraph('系統功能 使用案例與流程',style='Subtitle')
p('版本 v1.3　更新日期 2026-11-23　狀態 需求檢閱版',size=10)
p('本文件供業主、商戶串接人員、客服、財務與工程師共同檢閱，將目前確認的功能、操作角色、帳務原則及流程整合為同一版。請先確認每個角色要達成的目標，再核對款項從付款到歸戶與實際下發的各個階段。')
doc.add_heading('專案定位',level=2)
p('平台介於包網商戶與上游信用卡金流之間，負責收銀台、信用卡渠道銜接、付款結果同步、商戶與代理帳務，以及人工 USDT 下發的申請與紀錄。玩家點數與上分由包網管理。')
doc.add_heading('本版確認的主流程',level=2)
bullets(['先選渠道並確認幣別、匯率與兩位小數換算金額，玩家決定後才建立正式付款訂單。','付款以有效通知或 API 查詢核實；完成請款及結算報表對帳由財務人工處理。','財務確認實際到款與結款後，逐單計算商戶、代理及公司份額，再換算 USDT 歸戶。','商戶與代理從後台申請下發，送出立即占用自身合資格餘額，由財務確認並交額外財務人員外部人工轉帳。'])
doc.add_heading('本版狀態',level=2)
p('12 個 Use Case 已整理，附角色關聯圖及 6 組詳細流程圖。主流程只剩信用卡端事後取消與拒付追回兩項待討論；API 欄位、進位、USDT 精度及財務內部分工另列實作查證。尚未開始程式實作。')
p('閱讀索引　第 2 至 8 頁為功能、名詞與帳務；第 9 頁為角色關聯圖；第 10 至 15 頁為使用案例；第 16 至 21 頁為流程圖；第 22 頁為檢閱與驗收。',size=10)
p('本版是對現有規格的整合快照，未新增產品決策。費率及匯率範例均為說明用假設，不代表 Fiuu 合約報價或實際已開通能力。',size=10)

# 2.
page('1 系統範圍與角色')
p('首版服務包網商戶的玩家信用卡入金，最終以 USDT 記錄商戶結算及代理佣金下發。前台付款、上游收單、財務入款與外部轉帳各有不同責任邊界。')
table(['角色或系統','負責內容'],[
('包網系統','發起入金、查單與查商戶餘額；接收平台通知後自行上分。'),('玩家','選渠道與確認金額，於 Fiuu／發卡行頁面輸入卡片資料及完成 3DS。'),('本平台','渠道及費率、訂單、結果通知、查帳、對帳紀錄、USDT 歸戶與下發紀錄。'),('Fiuu／信用卡端','承載卡片輸入、授權與付款結果，提供實際可用的交易／結算資料。'),('總控與客服','依權限開戶、配置、查單、渠道開關及問題處理。'),('財務與額外付款人員','財務人工請款、對帳與下發確認；額外財務人員在系統外轉帳。'),('代理','管理名下商戶及報價、查自身佣金並申請下發；不操作渠道開關。')],[1.55,5.65])
doc.add_heading('組織及歸屬',level=2)
p('只設總部與直屬代理兩層。商戶可直屬總部或隸屬一個代理，同一商戶所有渠道共用該歸屬。查帳子帳號不是下一層代理。每筆訂單保存當時代理歸屬，後續更換代理不改寫舊單與佣金。')
doc.add_heading('首版不包含',level=2)
p('玩家出金、玩家代付、對外商戶下發申請 API、平台自動鏈上轉帳、USDT 資金池與錢包餘額查詢，均不在現行範圍。泰國 QR 等其他支付方式未納入本版已確認交付範圍。')

# 3.
page('2 名詞與幣別定義')
p('金額一律搭配幣別及所處階段。刷卡幣別、上游結算幣別與銀行實際入款幣別可以不同，商戶最終收款資產仍是 USDT。')
table(['名詞','本文件用法'],[
('商戶建單幣別','商戶包網站使用及提供的原始幣別，例如 SGD。'),('刷卡幣別','選定渠道實際送刷的交易幣別，亦稱目標幣別，例如 TWD。'),('上游結算幣別','上游結算報表記載的結算淨額幣別，依實際資料記錄，不預設等於刷卡幣別。'),('實際入款幣別','上游實際打款至平台財務的法幣，亦稱上游下發幣別，例如 MYR。'),('轉 U 基礎幣別','財務本批選用刷卡幣別或實際入款幣別，作各方份額及 USDT 換算基礎。'),('渠道本金 B','換算至刷卡幣別後、不含玩家外加手續費的本金。'),('玩家外加費 BF','平台另外向玩家收取的百分比加單筆固定費。'),('實刷金額 C','本金 B 加玩家外加費 BF，實際送往信用卡端的金額。'),('付款成功','已核實上游付款結果，不等於上游結算款已入銀行帳。'),('請款與結款確認','財務人工處理請款與對帳，並在平台確認已結款；不能由付款成功直接推定完成。'),('USDT 歸戶','財務將換算的份額記入各方帳本，不等於已向外轉帳。'),('USDT 下發','依申請在系統外人工支付 USDT，核實後記錄結果。')],[1.6,5.6],size=10)
p('Fiuu 的交易識別、SettlementCurrency 及換匯欄位應按本案樣本對應。上述中文名詞供團隊溝通，不直接替代上游 API 的原始欄位。',size=10)

# 4.
page('3 總控後台功能')
table(['功能','設定與操作內容'],[
('上游及渠道管理','技術資料、上游帳號關聯、刷卡／結算幣別、渠道成本百分比及單筆固定費。'),('商戶管理','建單幣別、API 身分、通知與返回網址、歸屬、帳號狀態及逐渠道配置。'),('代理管理','直屬代理及獲配渠道，設定總部對代理報價；代理商戶只能使用其代理獲配渠道。'),('逐渠道報價','顯示唯讀基準與兩項非負加價，分別形成百分比及固定費。任一項低於上層基準即拒絕設定。'),('玩家外加費','依商戶及渠道設定百分比加單筆固定費；玩家確認頁顯示，商戶與代理帳表隱藏。'),('渠道開關','總開關及商戶開關；關總開關連動關商戶，重開總開關不自動恢復商戶。'),('調價及一鍵停用','可一鍵關閉全部渠道；人工調成本與下層報價，檢查合法後逐一恢復。'),('每日匯率','按幣別人工設定當日固定匯率；建單前確認匯率及金額，日後可引用當筆依據。'),('權限與稽核','依現有帳號權限與資料範圍操作，登入 IP 白名單；開關、報價、改單及財務操作留紀錄。')],[1.5,5.7],size=10)
p('費率修改不設核准流程，儲存後適用新訂單；上層成本變更不自動改下層報價。已建立訂單使用自身費率與代理資料，不能回查現行設定替代。')
p('代理沒有渠道開關權限，需在系統外聯絡客服。可否擴充總控／商戶／代理子帳號依現有架構可行性確認，不預設所有子帳號均可申請下發。',size=10)

# 5.
page('4 商戶代理客服與財務後台')
doc.add_heading('商戶後台',level=2)
bullets(['查自身訂單、原始建單金額、商戶扣費及結款／歸戶進度。','查看 USDT 可下發、凍結與處理中款項，填 USDT 金額及本次地址申請下發，追蹤付款紀錄。','商戶畫面、API、統計與匯出隱藏玩家外加費及含費實刷總額。'])
doc.add_heading('代理後台',level=2)
bullets(['依獲配渠道管理名下商戶及報價，只看自己歸屬的歷史訂單與佣金。','佣金逐筆訂單計算；對應商戶款已下發且無凍結等限制，才具備可結算條件。','從自身後台申請 USDT 下發；渠道開關只讀，玩家外加費不揭露。'])
doc.add_heading('客服作業',level=2)
bullets(['依權限開戶配置、查單與渠道開關；未知結果查證，有成功證據時確認成功並補通知。','處理通知衝突、爭議及單筆凍結，商戶下發沿用既有客服確認關卡。','由平台人員設定商戶 TG 群組；事件範圍、限速及摘要細節仍為草案。'])
doc.add_heading('財務作業',level=2)
bullets(['人工處理完成請款，核對上游結算明細與銀行入款，在平台確認結款。','選轉 U 基礎幣別、逐單計算各方份額與佣金，輸入 USDT 換算資料並確認歸戶。','負責下發確認，交額外財務人員外部轉帳；核實結果後記錄付款與證明。內部回填與覆核分工列實作核對。'])

# 6.
page('5 系統串接資料與狀態')
p('下游商戶共用平台自己的 Fiuu Merchant ID，各商戶仍有獨立的本平台 API 身分、費率、帳本與資料範圍。共用上游帳號的實際開通能力須按本案資料核對。')
table(['對外功能','用途'],[('入金建單','完成渠道與金額確認後，建立正式付款訂單，回傳後續付款入口。'),('訂單查詢','商戶核對自己的訂單與狀態，不回傳玩家費或含費實刷額。'),('商戶餘額查詢','查本商戶合資格餘額與分類，不查玩家點數或鏈上錢包。')],[1.4,5.8])
p('選渠道／報價準備發生在正式建單前，如何提供此入口由工程師對接，不在本文件擅自新增 API 名稱。卡片資料與 3DS 由上游頁面承載。')
table(['狀態維度','必須分開表示'],[('付款','等待、處理中、成功、失敗與未知結果。成功不得改普通失敗；有效成功可更正先前失敗。'),('請款與上游結算','保留請款處理、上游結算明細與本平台人工確認紀錄，不由成功回呼直接合併。'),('實際入款與歸戶','已到款、已核對及已歸戶各有紀錄，重複歸戶須拒絕。'),('爭議與下發','爭議、凍結、申請占用與實際付款分開；已下發只列歷史，不當成仍可凍結的餘額。')],[1.4,5.8],size=10)
p('每單保存各方單號、渠道、商戶、代理及費率資料、原始／換算／實刷金額與時間。有效通知與查單需核對簽章、單號、金額與幣別；包網重複通知不能重複上分。平台不儲存完整卡號、CVV 或 OTP。',size=10)

# 7.
page('6 手續費公式與分潤範例')
p('所有費用只採百分比加單筆固定費，沒有最低手續費。上游實際成本按含玩家費的實刷 C 計算；平台對商戶及代理報價按本金 B 計算。以下皆為同幣假設，不含其他稅費。')
formula('玩家費與實刷','BF = B × rb + fb;   C = B + BF')
formula('上游成本','UC = C × ru + fu')
formula('商戶扣費與應得','MF = B × rm + fm;   M = B − MF')
formula('代理成本與佣金','HF = B × rh + fh;   AF = MF − HF')
formula('公司帳務毛額','G = C − UC − M − AF')
p('r 表示百分比費率，f 表示單筆固定費；b、u、m、h 分別表示玩家、上游、商戶最終報價、總部對代理報價。直屬商戶 AF 為 0。公司毛額尚未扣其他稅費與營運成本，不能稱為淨利。',size=10)
table(['項目','直屬商戶範例','代理商戶範例'],[
('本金 B','100 SGD','100 SGD'),('玩家費及實刷','2%：BF 2，C 102','2%：BF 2，C 102'),('上游成本','5%＋2：UC 7.10','5%＋2：UC 7.10'),('商戶最終報價','6%＋3：MF 9','10%＋6：MF 16'),('總部對代理報價','不適用','7%＋4：HF 11'),('商戶應得 M','91 SGD','84 SGD'),('代理佣金 AF','0','5 SGD'),('公司毛額 G','3.90 SGD','5.90 SGD')],[1.8,2.7,2.7],size=10)
p('核對：91＋3.90＋7.10＝102；84＋5＋5.90＋7.10＝102。玩家額外 2 SGD 亦被上游抽取 5%，產生 0.10 SGD 增量成本，由公司負擔。內部費用與佣金保留完整精度；兩位小數僅已指定建單幣別轉刷卡幣別金額，進位方式另核對。',size=10)

# 8.
page('7 跨幣換匯與 USDT 歸戶範例')
p('財務可選刷卡幣別或實際入款幣別計算各方份額。刷卡幣別路徑引用當筆訂單給玩家的匯率；入款路徑再取得該單對應的刷卡至入款匯率。本金、固定費及計費結果必須統一幣別後運算。')
p('以下為直屬商戶假設：商戶 100 SGD，當筆 1 SGD＝20 TWD；上游 3%＋4 TWD，商戶 5%＋4 TWD，玩家外加 0.5%＋1 TWD。假設上游台幣計價、實收 MYR，且無其他稅費或保留款。',size=10)
table(['階段','金額與計算'],[('刷卡本金','100 SGD × 20＝2,000 TWD'),('玩家費與實刷','BF＝11 TWD；C＝2,011 TWD'),('預估上游成本與淨額','UC＝64.33 TWD；N＝1,946.67 TWD'),('商戶份額','MF＝104 TWD；M＝1,896 TWD'),('公司份額','G＝50.67 TWD；本例無代理佣金'),('假設實際入款匯率','1 TWD＝0.14 MYR；N＝272.5338 MYR'),('入款幣別各方份額','商戶 265.44 MYR；公司 7.0938 MYR')],[1.8,5.4],size=10)
table(['轉 U 路徑','財務輸入的假設匯率','商戶 USDT','公司 USDT'],[('刷卡幣別 TWD','1 USDT＝30 TWD','63.2','1.689'),('實際入款幣別 MYR','1 USDT＝4.2 MYR','63.2','1.689')],[1.65,2.65,1.45,1.45],size=10)
p('兩條路徑在本例結果相同，是因為假設匯率互相對應；實際批次須以財務選定基礎及上游實收核對，不保證永遠相同。正常額外成本與匯差由公司吸收。代理情境仍逐單計算佣金，不能用整批平均分成。')
p('上游成本為估算，須核對報表實扣且避免重扣。表內匯率不是即時行情或 Fiuu 報價；USDT 輸入欄位、對外精度與尾差列實作查證。',size=10)

# 9.
page('8 Use Case 角色關聯圖',landscape=True)
p('下圖只連結每項功能的主參與角色。協作角色、權限與例外見後續使用案例；連線不代表時間順序或全部帳號都有操作權限。',size=10.5)
image(association,width=9.5)
p('UC08 亦涉及代理及財務查帳；UC05 與 UC10 需上游資料及財務協作。代理不操作渠道開關，外部付款與上游收卡皆不在平台內執行。',size=10)

# 10-15: all twelve cases have goals, actors, preconditions, flow, result, exceptions.
CASES=[
('UC01 開戶與渠道配置','讓直屬或代理名下商戶取得正確渠道、幣別與報價。','總控、有權限客服；代理處理自己名下商戶。','上游渠道已建立，操作者具有對應權限。','建立商戶及 API 身分，設定建單幣別與單一代理歸屬；選可用渠道，填兩項非負加價，檢查各項基準後儲存，依權限操作啟用。','商戶可用渠道及報價可追溯；代理商戶不能使用代理未獲配渠道。','負加價或報價低於上層即拒絕；初次啟用與子帳號細節依現有架構核對。'),
('UC02 渠道調價與恢復','在成本異動時停止受影響新交易，完成調整後恢復。','總控／客服操作開關，代理重新設定名下商戶報價。','需調整成本或報價；修改帳號有權限。','關閉該渠道總開關，必要時一鍵關閉全部；通知商戶／代理，人工修改各層報價，檢查後先開總開關再逐一開商戶。','上層改價不自動連動下層，所有操作保留前後值及時間。','已送上游交易繼續；未送舊單失效須重提。代理不能開關，不設系統內申請或費率核准。'),
('UC03 建單與確認付款','讓玩家選定付款渠道並完成信用卡支付。','玩家、包網、本平台與 Fiuu／發卡行。','玩家有入金金額；商戶與渠道可用。','先選渠道，確認建單與刷卡幣別、匯率、兩位小數金額及外加費；玩家決定後正式建單，送單前檢查有效性，再導向上游收卡與 3DS。','建立固定渠道及金額的訂單、費率與代理資料，以及付款嘗試紀錄。','渠道關閉或舊單無效時重提；返回頁不代表付款成功。兩位小數進位方式未另指定。'),
('UC04 結果同步與查單','讓包網取得可信付款結果並且只上分一次。','平台、包網、上游；必要時客服協助。','收到上游通知或有可回查的交易識別。','驗證通知或用 API 查單，核對各方單號、簽章、金額與幣別，冪等更新結果並可靠通知包網，由包網依原始訂單金額上分。','有效成功只入帳一次，通知可追蹤重試及包網回應。','未知保留補查，不直接判失敗；有效成功可更正先前失敗，成功後普通失敗保留成功並提醒異常。'),
('UC05 結款與 USDT 歸戶','把已收且核對完成的款項記入各方 USDT 帳本。','有權限財務，上游提供資料。','財務已人工處理請款；需有結算資料、實際入款及可核對訂單。','人工核對結算報表與銀行入款並確認結款，排除凍結及已歸戶單；選刷卡或入款幣別，引用適用當筆匯率，逐單算各方份額，輸入 USDT 換算資料並確認批次。','保存逐單分配與匯率依據；商戶歸戶，代理另受佣金結算資格限制。','未到款或未確認不得歸戶；重複歸戶須拒絕。上游已扣費不可再扣一次。'),
('UC06 商戶下發申請','讓商戶提領自身符合資格的 USDT。','商戶、客服、確認財務及額外外部付款人員。','有足夠可下發餘額，且無相關凍結限制。','填金額與本次地址，送出立即占用；沿用客服確認並由財務確認，付款前查凍結與占用，外部財務人工轉帳後核實並記錄結果。','申請、確認、付款與憑證各自可追溯；實際完成後才記已下發。','不得超額或重複付款。付款未知時保留待查，占用處理與內部覆核列實作核對。'),
('UC07 代理佣金與下發申請','讓代理查逐單佣金並申請合資格 USDT 下發。','代理、確認財務及額外外部付款人員。','佣金依原訂單歸屬計算；對應商戶款已下發且無凍結等限制。','逐單以商戶扣費減總部對代理收費算佣金，查看可結算餘額；填 USDT 金額與地址申請，立即占用，由財務確認並交外部人工轉帳。','佣金可回溯原單，不以批次總量平均分配；付款紀錄與商戶下發區分。','商戶已下發也不能解除佣金凍結；部分下發對原單資格的欄位銜接列實作核對。'),
('UC08 訂單與帳表查詢','讓各角色核對自己能看的訂單、費用及餘額。','商戶、代理、財務與其他獲授權平台人員。','登入權限及資料範圍合法。','依日期、渠道、商戶、代理及各階段狀態查明細，提供日／週／月對帳與累計，從餘額可回溯訂單、歸戶與付款。','舊單按代理快照隔離，新舊代理只看各自歸屬；授權總部可查完整歷史。','商戶與代理不得取得玩家費；商戶另隱藏含費實刷總額，限制同樣適用 API、統計與匯出。'),
('UC09 異常查單與補通知','查明未知或矛盾結果並可靠更正通知。','有權限客服，必要時財務及上游協助。','玩家、商戶反映問題，或系統收到未知／不一致結果。','依各方單號與上游證據核對，查明成功時有權限帳號可確認成功並補通知，保存原因、證據與操作時間。','成功維持可信且只入帳一次；通知衝突記錄與 TG 提醒可追蹤。','沒有證據時保留待查，不因逾時直接判失敗；人工失敗確認權限仍按既有實作核對。'),
('UC10 爭議凍結與追回','限制涉案未付金額並保留原單可追溯性。','客服、財務、上游。','收到爭議、事後取消或拒付相關事件。','已確認爭議處理限制該單未下發商戶款及未結算代理佣金；拒付要求追回時依原單向原商戶扣回方向保留，處理結果用獨立調整紀錄。','原付款成功不改普通失敗，其他正常訂單不因單筆爭議凍結。','R05 信用卡事後取消與 R06 拒付追回細節待討論；不預設負餘額、費用退還或自動解凍。'),
('UC11 每日匯率設定','提供建單前確認及後續財務可引用的換匯依據。','有權限財務／平台設定帳號。','依幣別人工維護當日設定。','設定每日固定匯率，玩家先確認幣別及兩位小數換算金額再建單；財務選刷卡幣別用當筆玩家匯率，選入款幣別再引用本單入款匯率。','保留可追溯依據，既有訂單不被隔日現行匯率改寫；歸戶另記 USDT 換算。','不限定逐單匯率快照儲存形式。每日切換、進位與 USDT 精度列實作查證。'),
('UC12 商戶 TG 群組設定','由平台人員維護商戶通知對應。','有權限平台人員／客服。','商戶需指定自己的 TG 群組。','設定群組對應，按事件及資訊權限提供提醒；通知工作不得阻塞正式訂單結果通知與帳務。','設定角色已確認；TG 只提供提醒，訂單正式結果以平台與 API 紀錄為準。','通知種類、收件群組、限速、摘要與重試仍為草案，留後續版本；不擴大為商戶自行綁定。'),
]
for start in range(0,12,2):
    page(f'{9+start//2} 使用案例詳述 {start+1} 至 {start+2}')
    for title,goal,actors,pre,main,result,exc in CASES[start:start+2]:
        doc.add_heading(title,level=2)
        p('目標與角色　'+goal+' 參與者為'+actors,size=11.5)
        p('前提　'+pre,size=11.5)
        p('主流程　'+main,size=11.5)
        p('完成結果　'+result,size=11.5)
        p('例外與核對　'+exc,size=11)

# 16-21: six complete flow diagrams at landscape print size.
flow_titles=[
('15 開戶與渠道配置流程','UC01','設定渠道、商戶／代理歸屬及逐渠道報價，檢查兩項基準後儲存與啟用。','代理沒有開關權。初次啟用及子帳號操作銜接列實作核對。'),
('16 渠道調價與恢復流程','UC02','先停用、通知及人工修正，檢查後逐渠道開總開關，再逐一開商戶。','總開關開啟不自動恢復商戶；已送上游繼續，未送舊單失效。'),
('17 玩家入金與結果同步流程','UC03 與 UC04','先選渠道與確認幣別、匯率及金額，再正式建單並跳轉上游付款。','API／通知核實結果後由包網上分一次。付款未知保留查核；返回頁不作付款依據。'),
('18 財務結款與歸戶流程','UC05 與 UC11','財務人工請款、對帳及確認到款後，選基礎幣別逐單算各方份額，再換 USDT。','刷卡用原單對玩家匯率；入款路徑再取本單對應匯率。歸戶不等於外部轉帳。'),
('19 商戶與代理下發流程','UC06 與 UC07','符合資格的金額申請即占用，由財務確認並交外部人員轉帳。','佣金逐單計算，仍受對應商戶款已下發與凍結條件限制。R05 不指本流程當下撤回申請。'),
('20 異常查單與爭議流程','UC09 與 UC10','付款矛盾保留可信成功結果；爭議凍結與追回以原單關聯處理。','R05 事後取消、R06 拒付追回仍待討論。圖中的橘色節點不可視為已確認實作細則。'),
]
for (title,ids,intro,notes),asset in zip(flow_titles,flows):
    page(title,landscape=True)
    p(ids+'　'+intro,size=10.5)
    image(asset,width=9.5)
    p(notes,size=10.5)
    p('圖例　藍色為已確認主流程，灰色為外部作業，橘色為待討論或仍需實作核對的細節。',size=10)

# 22.
page('21 檢閱狀態與驗收案例')
table(['檢閱項目','本版狀態'],[
('R01','付款 API／有效通知核對；人工請款與人工對帳的方向已確認。'),('R02','先選渠道、確認幣別與匯率，再建正式單，已確認。'),('R03','兩位小數換算顯示及刷卡／入款兩條路徑已確認。'),('R04','下發確認責任歸財務，已確認。'),('R05','信用卡端隔一段時間後通知取消，取消後帳務與狀態仍待討論。'),('R06','佣金逐單計算已確認，拒付扣回金額、匯率、費用與不足額處理待討論。')],[1.1,6.1],size=10)
doc.add_heading('主要驗收案例',level=2)
bullets(['建單前已確認渠道與換算金額；前端竄改、關閉渠道或無效舊單不得送上游。','100 SGD 費用範例可重現；代理佣金依每單差額，內部小數不被任意截斷。','相同上游通知與商戶通知重送，不重複入帳或上分；失敗可由有效成功更正，成功不改普通失敗。','未到款、未人工確認或凍結款不得歸戶；同筆不得重複歸戶或付款。','申請占用與完成下發分開；商戶下發完成不自動解除代理佣金凍結。','代理不能操作渠道開關；商戶／代理查詢及匯出維持資料與玩家費限制。'])
p('實作查證包含 API 簽章及狀態欄位、上游實際匯率與費用樣本、兩位小數進位、含玩家費的對外實刷精度、USDT 精度與尾差，以及財務內部回填／覆核與付款未知占用。這些細節未被本輪回答完整指定。',size=10)
p('文件依據　docs/DECISIONS.md、docs/REQUIREMENTS.md、docs/SPECIFICATION.md、docs/USE_CASES.md 及 docs/OPEN_QUESTIONS.md，截至 2026-11-23。請款人工作業不直接推定 Fiuu AUTH／SALS 的實際帳號模式。',size=9)

# Exact decimal checks for the numeric examples; no external rate lookup involved.
b=D('2000');bf=b*D('.005')+1;c=b+bf;uc=c*D('.03')+4;m=b-(b*D('.05')+4);g=c-uc-m
assert (c,uc,m,g)==(D('2011'),D('64.33'),D('1896'),D('50.67'))
assert m/D(30)==D('63.2') and g/D(30)==D('1.689')
assert m*D('.14')/D('4.2')==D('63.2')
assert g*D('.14')/D('4.2')==D('1.689')
doc.save(OUT)
print(str(OUT))
print('Expected manual page units: 22; confirm rendered pagination before delivery.')
