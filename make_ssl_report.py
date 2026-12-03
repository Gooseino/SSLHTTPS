from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak, KeepTogether
from xml.sax.saxutils import escape
from PIL import Image as PILImage

ROOT=Path(__file__).resolve().parent
ASSET=ROOT/'ssl-demo'
OUT=ROOT/'SSL_HTTPS_report.pdf'
for name, file in [('TNR','times.ttf'),('TNR-B','timesbd.ttf'),('TNR-I','timesi.ttf')]:
    pdfmetrics.registerFont(TTFont(name,str(Path('C:/Windows/Fonts')/file)))
pdfmetrics.registerFontFamily('TNR',normal='TNR',bold='TNR-B',italic='TNR-I',boldItalic='TNR-B')

W,H=A4
margin=22*mm
width=W-2*margin
styles={
 'kicker': ParagraphStyle('kicker',fontName='TNR-B',fontSize=12,leading=15,alignment=TA_CENTER,spaceAfter=7),
 'title': ParagraphStyle('title',fontName='TNR-B',fontSize=22,leading=26,alignment=TA_CENTER,spaceAfter=8),
 'date': ParagraphStyle('date',fontName='TNR',fontSize=11,leading=14,alignment=TA_CENTER,textColor=colors.HexColor('#414141'),spaceAfter=16),
 'h': ParagraphStyle('h',fontName='TNR-B',fontSize=14,leading=17,spaceBefore=12,spaceAfter=6,keepWithNext=True),
 'p': ParagraphStyle('p',fontName='TNR',fontSize=12,leading=15.5,spaceAfter=7,alignment=TA_LEFT),
 'caption': ParagraphStyle('caption',fontName='TNR-I',fontSize=10,leading=12.5,alignment=TA_CENTER,spaceBefore=5,spaceAfter=8,textColor=colors.HexColor('#4b4b4b')),
 'cell': ParagraphStyle('cell',fontName='TNR',fontSize=11,leading=13.4),
 'cellbold': ParagraphStyle('cellbold',fontName='TNR-B',fontSize=11,leading=13.4),
 'src': ParagraphStyle('src',fontName='TNR',fontSize=10,leading=13,spaceAfter=3),
}
def p(text,style='p'): return Paragraph(text,styles[style])
def img(filename,w):
    path=ASSET/filename
    with PILImage.open(path) as im:
        iw,ih=im.size
    return Image(str(path),width=w,height=w*ih/iw)
def link(url,label=None):
    return f'<link href="{escape(url)}" color="#17487D">{escape(label or url)}</link>'
site='https://ssl-https-lab-261203.infinityfreeapp.com/'
story=[
 p('ПРАКТИЧЕСКАЯ РАБОТА','kicker'),
 p('Работа с SSL и HTTPS','title'),
 p('Дата выполнения: 3 декабря 2026 г.','date'),
 p('Цель работы','h'),
 p('Разместить тестовый веб-сайт на бесплатном хостинге, обеспечить доступ по HTTPS, проверить действительность SSL/TLS-сертификата и доступность сайта в интернет-браузере.'),
 p('1. Выбор хостинга','h'),
 p('В качестве хостинга выбран InfinityFree. Тариф Free предоставляется бесплатно без ограниченного пробного периода, включает 5 ГБ дискового пространства, бесплатные поддомены и SSL для прямых поддоменов. Покупать домен или сертификат не потребовалось.'),
 p('2. Создание и размещение сайта','h'),
 p('В личном кабинете InfinityFree выбран раздел Hosting Accounts → Create Account. Затем выбран тариф Free, проверена доступность поддомена <b>ssl-https-lab-261203.infinityfreeapp.com</b> и создан хостинг-аккаунт с названием SSL and HTTPS lab. После инициализации аккаунту присвоен статус Active.'),
]
# One authentic account screenshot with the separate cropped status and tariff details.
evidence=Table([[img('hosting-domain.jpg',108*mm), [img('active-status.jpg',37*mm),Spacer(1,4*mm),img('free-plan.jpg',37*mm)]]],colWidths=[113*mm,width-113*mm],hAlign='CENTER')
evidence.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'MIDDLE'),('LEFTPADDING',(0,0),(-1,-1),0),('RIGHTPADDING',(0,0),(-1,-1),3),('TOPPADDING',(0,0),(-1,-1),0),('BOTTOMPADDING',(0,0),(-1,-1),0)]))
story += [evidence,p('Рисунок 1. Созданный домен, активный статус и бесплатный тариф в панели InfinityFree.','caption'),
 p('Веб-сервер автоматически разместил стартовую страницу в каталоге <b>htdocs</b>. Она использована в качестве минимального сайта для проверки HTTPS.'),
 p('Адрес сайта: '+link(site,site)),
 p('3. Получение SSL-сертификата','h'),
 p('Для бесплатного поддомена InfinityFree автоматически применяется общий wildcard-сертификат для *.infinityfreeapp.com. Отдельный выпуск или установка индивидуального сертификата не требуются: сертификат передаётся веб-сервером при TLS-соединении.'),
 p('Источники: '+link('https://www.infinityfree.com/','условия бесплатного хостинга')+'; '+link('https://forum.infinityfree.com/t/changes-to-ssl-for-free-subdomains/110169/','автоматический SSL для поддоменов')+'.','src'),
 PageBreak(),
 p('4. Проверка сертификата и HTTPS','h'),
 p('С помощью клиента с включённой проверкой доверия к сертификатам выполнено TLS-соединение с указанным доменом. Сертификат успешно прошёл проверку имени хоста и цепочки доверия. Получены следующие фактические параметры:'),
]
rows=[
 ('Параметр','Результат'),
 ('Издатель сертификата','ZeroSSL ECC DV SSL CA 2 (ZeroSSL GmbH)'),
 ('Имя сертификата (CN)','infinityfreeapp.com'),
 ('Допустимые имена (SAN)','infinityfreeapp.com; *.infinityfreeapp.com'),
 ('Срок действия (UTC)','22.11.2026 00:00 — 20.02.2027 23:59:59'),
 ('Версия протокола','TLS 1.3'),
 ('Набор шифров','TLS_AES_256_GCM_SHA384'),
 ('Ответ HTTPS','200 OK; тип содержимого text/html'),
]
t=Table([[p(a,'cellbold' if i==0 else 'cell'),p(b,'cellbold' if i==0 else 'cell')] for i,(a,b) in enumerate(rows)],colWidths=[63*mm,width-63*mm],hAlign='LEFT')
t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#e7edf3')),('GRID',(0,0),(-1,-1),0.5,colors.HexColor('#c8cdd1')),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('LEFTPADDING',(0,0),(-1,-1),8),('RIGHTPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),3)]))
story += [t,Spacer(1,3*mm), p('5. Открытие сайта в интернет-браузере','h'),
 p('В адресной строке браузера открыт '+link(site,site)+'. Отобразилась стартовая страница InfinityFree «Your domain is ready!», подтверждающая работоспособность созданного сайта.'),
 img('browser-site.jpg',126*mm),
 p('Рисунок 2. Фактическое отображение сайта при открытии адреса по HTTPS.','caption'),
 p('Вывод','h'),
 p('Хостинг и домен созданы, HTTPS работает с действительным сертификатом. Из-за '+link('https://status.infinityfree.com/issues/2026-12-03-ftp-server-down/','сбоя панели InfinityFree')+' собственный index.html и правило HTTP → HTTPS подготовлены, но не загружены. HTTP отвечает 200 OK; принудительное перенаправление пока не включено.'),
]
def footer(canv,doc):
    canv.saveState()
    canv.setFont('TNR',10)
    canv.setFillColor(colors.HexColor('#555555'))
    canv.drawCentredString(W/2,12*mm,str(doc.page))
    canv.restoreState()
doc=SimpleDocTemplate(str(OUT),pagesize=A4,rightMargin=margin,leftMargin=margin,topMargin=17*mm,bottomMargin=19*mm,title='Работа с SSL и HTTPS',author='')
doc.build(story,onFirstPage=footer,onLaterPages=footer)
with ZipFile(ROOT/'SSL_HTTPS_site_source.zip','w',ZIP_DEFLATED) as z:
    for name in ('index.html','.htaccess'):
        z.write(ASSET/name,name)
print(OUT)
