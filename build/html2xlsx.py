# -*- coding: utf-8 -*-
"""
html2xlsx.py  ―  パラメータシート HTML → Excel（.xlsx）変換
Microsoft Intune パラメータシート（INT-PARAM-2026-01）用
使い方: python build/html2xlsx.py
"""
import io, os, re, html as H
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC_PARAM = os.path.join(BASE, '02_parameter_sheet.html')
SRC_SRC = os.path.join(BASE, '03_source_list.html')
OUT = os.path.join(BASE, 'Microsoft_Intune_パラメータシート_INT-PARAM-2026-01.xlsx')

# ---------- 体裁 ----------
JP = 'Yu Gothic'
ACCENT = '1F4E79'
HEAD_FILL = PatternFill('solid', fgColor=ACCENT)
GRP_FILL = PatternFill('solid', fgColor='E8EEF5')
ALT_FILL = PatternFill('solid', fgColor='F7F9FC')
WARN_FILL = PatternFill('solid', fgColor='FFF8E6')
META_FILL = PatternFill('solid', fgColor='F5F7FA')
THIN = Side(style='thin', color='D7DEE7')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
F_HEAD = Font(name=JP, size=10, bold=True, color='FFFFFF')
F_BODY = Font(name=JP, size=10)
F_SMALL = Font(name=JP, size=9)
F_MONO = Font(name='Consolas', size=10)
F_TITLE = Font(name=JP, size=20, bold=True, color='16202C')
F_KICK = Font(name=JP, size=10, bold=True, color=ACCENT)
F_SUB = Font(name=JP, size=11, bold=True, color=ACCENT)
TOP = Alignment(vertical='top', wrap_text=True)
TOPL = Alignment(vertical='top', horizontal='left', wrap_text=True)
CEN = Alignment(vertical='center', horizontal='center', wrap_text=True)


def text(frag: str) -> str:
    """HTML 断片 → プレーンテキスト（タグ表記は【 】で残す）"""
    frag = re.sub(r'<span class="tag[^"]*">(.*?)</span>', r'【\1】', frag, flags=re.S)
    frag = re.sub(r'<br\s*/?>', ' / ', frag)
    frag = re.sub(r'<[^>]+>', '', frag)
    return H.unescape(frag).replace('　', ' ').strip()


# ---------- パラメータ行の抽出 ----------
def parse_params():
    s = io.open(SRC_PARAM, encoding='utf-8').read()
    body = s[s.index('<tbody>'):s.index('</tbody>')]
    cats, rows, cur = [], [], ('', '')
    for m in re.finditer(r'<tr(.*?)>(.*?)</tr>', body, re.S):
        attrs, inner = m.group(1), m.group(2)
        if 'class="grp"' in attrs:
            label = text(inner)                       # 例: ILC｜ライセンス・…（28 件）
            code, name = label.split('｜', 1)
            name = re.sub(r'（\d+\s*件）$', '', name).strip()
            cur = (code.strip(), name)
            cats.append((code.strip(), name))
            continue
        tds = re.findall(r'<td[^>]*>(.*?)</td>', inner, re.S)
        if len(tds) != 7:
            continue
        pid, pname, dflt, rng, unit, scope, src = [text(t) for t in tds]
        flag = ''
        joined = ' '.join(tds)
        if '【未確認】' in text(joined) or '未確認' in (dflt + rng):
            flag = '未確認'
        if '記載不一致' in (dflt + rng):
            flag = '記載不一致' if not flag else flag + '／記載不一致'
        rows.append([len(rows) + 1, cur[0], cur[1], pid, pname, dflt, rng, unit, scope, src, flag or '—'])
    return cats, rows


# ---------- 出典の抽出 ----------
def parse_sources():
    s = io.open(SRC_SRC, encoding='utf-8').read()
    out = []
    for m in re.finditer(r'<tr>\s*<td class="id">(S-\d+)</td>(.*?)</tr>', s, re.S):
        sid, rest = m.group(1), m.group(2)
        tds = re.findall(r'<td[^>]*>(.*?)</td>', rest, re.S)
        if len(tds) < 4:
            continue
        title, date, how = text(tds[0]), text(tds[1]), text(tds[2])
        cell = tds[3]
        url = re.search(r'href="([^"]+)"', cell)
        url = url.group(1) if url else ''
        after = cell.split('</a>', 1)[1] if '</a>' in cell else ''
        out.append([sid, title, date.replace(' / ', ' '), how, url, text(after)])
    out.sort(key=lambda r: int(r[0].split('-')[1]))
    return out


# ---------- 共通の書式付けヘルパ ----------
def style_header(ws, headers, widths, row=1):
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = F_HEAD, HEAD_FILL, CEN, BOX
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = 30


def page_setup(ws, landscape=True, fit_w=1, repeat='1:1'):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    if repeat:
        ws.print_title_rows = repeat
    ws.oddFooter.center.text = 'INT-PARAM-2026-01 v1.0    &P / &N'
    ws.oddFooter.center.size = 9
    ws.oddFooter.center.font = JP
    ws.sheet_view.showGridLines = False


# =========================================================================
cats, rows = parse_params()
sources = parse_sources()
wb = Workbook()

# ---------- 00_表紙 ----------
ws = wb.active
ws.title = '00_表紙'
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 22
ws.column_dimensions['C'].width = 110

ws['B2'] = 'INT-PARAM-2026-01'; ws['B2'].font = F_KICK
ws['B3'] = 'Microsoft Intune  パラメータシート'; ws['B3'].font = F_TITLE
ws.row_dimensions[3].height = 30
for col in ('B', 'C'):
    ws[col + '4'].border = Border(bottom=Side(style='medium', color=ACCENT))

meta = [
    ('文書番号', 'INT-PARAM-2026-01'),
    ('版数', 'v1.0'),
    ('作成日', '2026-09-19'),
    ('文書種別', 'パラメータシート（第II編）'),
    ('対応文書', '第I編 技術仕様書（INT-SPEC-2026-01）／別冊 出典一覧表（INT-SRC-2026-01）'),
    ('対象製品', 'Microsoft Intune（Plan 1 / Plan 2 / Intune Suite）'),
    ('収録件数', '18 区分・{} パラメータ'.format(len(rows))),
    ('出典', 'Microsoft 公式ドキュメント（Microsoft Learn）43 件。参照日はすべて 2026-09-19。'),
    ('作成者', '導入推進担当'),
]
r = 6
for k, v in meta:
    ws.cell(row=r, column=2, value=k).font = Font(name=JP, size=10, bold=True, color='44556A')
    ws.cell(row=r, column=2).fill = META_FILL
    ws.cell(row=r, column=2).border = BOX
    ws.cell(row=r, column=2).alignment = TOPL
    c = ws.cell(row=r, column=3, value=v)
    c.font, c.border, c.alignment = F_BODY, BOX, TOPL
    r += 1

r += 1
ws.cell(row=r, column=2, value='シート構成').font = F_SUB
r += 1
sheets = [
    ('01_パラメータ一覧', '全 {} パラメータ。オートフィルターとウィンドウ枠固定を設定済み。'.format(len(rows))),
    ('02_区分別集計', '18 区分の件数と要確認件数。件数は COUNTIF 式で算出（行を増減しても自動で追従）。'),
    ('03_要確認一覧', '【未確認】【記載不一致】が付いた行の抽出。設計値として採用する前の確認対象。'),
    ('04_出典一覧', '出典 43 件の書誌情報と URL。「出典」列の S-NN と対応。'),
]
for name, desc in sheets:
    c = ws.cell(row=r, column=2, value=name)
    c.hyperlink = "#'{}'!A1".format(name)          # シート間リンク
    c.font = Font(name=JP, size=10, bold=True, color='2B6CB0', underline='single')
    c.border = BOX
    c.alignment = TOPL
    ws.cell(row=r, column=3, value=desc).font = F_BODY
    ws.cell(row=r, column=3).border = BOX
    ws.cell(row=r, column=3).alignment = TOPL
    r += 1

r += 1
ws.cell(row=r, column=2, value='列の定義').font = F_SUB
r += 1
coldef = [
    ('No.', '通し番号。並べ替え後に元の順序へ戻すために使用する。'),
    ('区分 / 区分名', 'パラメータ ID の先頭 3 文字と、その区分の名称。'),
    ('ID', '設計書の根拠欄に記載する識別子（例：ICP-005）。'),
    ('パラメータ', '設定項目の名称。'),
    ('既定値', 'Microsoft の既定値。「—」は既定値の定義がない、または該当しない。'),
    ('設定可能範囲・上限', '構成できる範囲、上限値、および挙動上の制約。'),
    ('単位 / 適用スコープ', '値の単位と、その値が効く範囲（テナント／デバイス／ポリシー等）。'),
    ('出典', '別冊 出典一覧表の出典 ID。04_出典一覧シートで URL を参照できる。'),
    ('要確認', '【未確認】公式で原文を確認できていない値／【記載不一致】公式内で記載が一致しない値。'),
]
for k, v in coldef:
    ws.cell(row=r, column=2, value=k).font = Font(name=JP, size=9, bold=True)
    ws.cell(row=r, column=2).border = BOX
    ws.cell(row=r, column=2).alignment = TOPL
    ws.cell(row=r, column=3, value=v).font = F_SMALL
    ws.cell(row=r, column=3).border = BOX
    ws.cell(row=r, column=3).alignment = TOPL
    r += 1

r += 1
for line in [
    '本シートの値はすべて Microsoft 公式ドキュメント（参照日 2026-09-19）に基づく。推定値は記載していない。',
    '数値は変更されうるため、適用前に 04_出典一覧シートの URL で最新の記載を確認すること。',
    '【未確認】【記載不一致】の行は、実環境での実測または公式ドキュメントでの再確認を行ってから採用すること。',
]:
    ws.cell(row=r, column=2, value=line).font = F_SMALL
    r += 1
page_setup(ws, landscape=False, repeat=None)

# ---------- 01_パラメータ一覧 ----------
ws = wb.create_sheet('01_パラメータ一覧')
headers = ['No.', '区分', '区分名', 'ID', 'パラメータ', '既定値', '設定可能範囲・上限', '単位', '適用スコープ', '出典', '要確認']
widths = [5.5, 6.5, 24, 10.5, 34, 20, 62, 7, 14, 10, 12]
style_header(ws, headers, widths)
for i, row in enumerate(rows, start=2):
    for j, v in enumerate(row, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.border = BOX
        c.alignment = CEN if j in (1, 2, 4, 8, 10, 11) else TOP
        c.font = F_MONO if j in (4, 10) else (F_SMALL if j in (5, 6, 7) else F_BODY)
        if i % 2 == 0:
            c.fill = ALT_FILL
        if j == 11 and v != '—':
            c.fill = WARN_FILL
            c.font = Font(name=JP, size=9, bold=True, color='7A5A12')
last = len(rows) + 1
ws.auto_filter.ref = 'A1:K{}'.format(last)
ws.freeze_panes = 'E2'
page_setup(ws)

# ---------- 02_区分別集計 ----------
ws = wb.create_sheet('02_区分別集計')
headers = ['区分', '区分名', '件数', '未確認', '記載不一致', '主な収録内容']
widths = [8, 32, 9, 9, 11, 92]
style_header(ws, headers, widths)
outline = {
    'ILC': 'Plan 1/2/Suite の階層、高度な機能 8 種、試用 90 日・250 人・1 回、デバイス専用ライセンスの制限',
    'IPF': 'Supported/Allowed の定義、iOS 17.x・macOS 14.x、Android 10.0/8.0、Windows 10 EOS、IME 非対応環境',
    'IEN': 'デバイス数 1〜15、適用外シナリオ、15 分の割り当て処理、DEM 1,000／標準 15、初期化要否',
    'IEA': 'APNs 365 日＋猶予 30 日、1 トークン 1,000 ポリシー、Shared iPad 24 ユーザー、デバイス名 63 文字',
    'IED': 'DA 終了、AE 4 形態と AOSP、Intune アプリ 2025.11.01（2026-05-01）、GMS 不在時の 8 時間',
    'IEW': 'MAM スコープ優先、device preparation はアプリ 25／スクリプト 10、Entra 参加のみ、診断 28 日',
    'ICF': 'ユーザー／デバイススコープの適用、競合の解決規則、削除時の挙動と 7 時間、複製は割り当て非継承',
    'ICP': '未割り当ての既定「準拠」、有効期間 30 日（1〜120）、アクション 0〜365 日と 0.25 刻み、メール 6 時間',
    'IAP': '30 GB、対話型インストール非対応、再起動猶予 1,440／15／240 分、スーパーセデンス 10／11',
    'IMA': '再試行 30 分／12／24 時間、PIN 4 桁・試行 5 回、オフライン 1,440 分・90 日、FIPS 140-2 検証済み',
    'IUP': '延期 0〜30／0〜365、アンインストール 2〜60、期限 2〜30、猶予 0〜7、期限起点はスキャン検出時',
    'ISE': '提供ベースラインとバージョン、旧版の読み取り専用化、VM 非推奨、CIS/NIST 準拠の否定',
    'ISC': 'IME 1.58.103.0、チェックイン 1 時間／8 時間の記載不一致、スクリプト 200 KB・30 分・3 回再試行',
    'ISU': 'EPM の昇格 5 種、Cloud PKI の CA 3 つ・CRL 7 日、Tunnel 64,000 接続、Remote Help の無人制御',
    'IRA': '組み込み 9 ロール、PIM 10 秒／15 分、スコープタグの 2 つの効果、MAA 7 種・3 日・50 除外',
    'IRP': '3 地域＋ローカル 3、所在は変更不可・移行は最大 24 か月、監査 2 年、デバイスアクション 180 日',
    'INW': 'SSL 検査非対応の一覧、ID 別エンドポイント、地域別 CDN、Windows 11 の MAA エンドポイント',
    'IOP': 'Wipe 500／Retire 1,000／Delete 1,000（日）、一括 100 台、共同管理 7 ワークロード、フィルター 200',
}
LIST = "'01_パラメータ一覧'"
for i, (code, name) in enumerate(cats, start=2):
    ws.cell(row=i, column=1, value=code).font = F_MONO
    ws.cell(row=i, column=2, value=name).font = F_BODY
    ws.cell(row=i, column=3, value='=COUNTIF({}!$B$2:$B${},$A{})'.format(LIST, last, i)).font = F_BODY
    ws.cell(row=i, column=4, value='=COUNTIFS({}!$B$2:$B${},$A{},{}!$K$2:$K${},"*未確認*")'.format(LIST, last, i, LIST, last)).font = F_BODY
    ws.cell(row=i, column=5, value='=COUNTIFS({}!$B$2:$B${},$A{},{}!$K$2:$K${},"*記載不一致*")'.format(LIST, last, i, LIST, last)).font = F_BODY
    ws.cell(row=i, column=6, value=outline.get(code, '')).font = F_SMALL
    for j in range(1, 7):
        c = ws.cell(row=i, column=j)
        c.border = BOX
        c.alignment = CEN if j in (1, 3, 4, 5) else TOP
        if i % 2 == 0:
            c.fill = ALT_FILL
tot = len(cats) + 2
ws.cell(row=tot, column=1, value='合計').font = Font(name=JP, size=10, bold=True, color=ACCENT)
ws.cell(row=tot, column=2, value='18 区分').font = Font(name=JP, size=10, bold=True, color=ACCENT)
for j, col in zip((3, 4, 5), ('C', 'D', 'E')):
    c = ws.cell(row=tot, column=j, value='=SUM({}2:{}{})'.format(col, col, tot - 1))
    c.font = Font(name=JP, size=10, bold=True, color=ACCENT)
for j in range(1, 7):
    c = ws.cell(row=tot, column=j)
    c.border = Border(left=THIN, right=THIN, top=Side(style='medium', color=ACCENT), bottom=THIN)
    c.fill = GRP_FILL
    if j in (1, 3, 4, 5):
        c.alignment = CEN
ws.freeze_panes = 'A2'
page_setup(ws)

# ---------- 03_要確認一覧 ----------
ws = wb.create_sheet('03_要確認一覧')
headers = ['No.', '区分', 'ID', 'パラメータ', '設定可能範囲・上限', '区分（要確認）', '確認方法の想定']
widths = [5.5, 6.5, 10.5, 40, 62, 13, 42]
style_header(ws, headers, widths)
flagged = [r for r in rows if r[10] != '—']
how = {
    '未確認': '公式ドキュメントでの再確認、または実環境での実測。推定値のまま設計値として採用しない。',
    '記載不一致': '公式ドキュメント内で値が食い違う。安全側（長いほう・厳しいほう）を前提に設計する。',
}
for i, row in enumerate(flagged, start=2):
    vals = [i - 1, row[1], row[3], row[4], row[6], row[10], how.get(row[10].split('／')[0], '')]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.border = BOX
        c.alignment = CEN if j in (1, 2, 3, 6) else TOP
        c.font = F_MONO if j == 3 else (F_SMALL if j in (4, 5, 7) else F_BODY)
        c.fill = WARN_FILL
ws.auto_filter.ref = 'A1:G{}'.format(len(flagged) + 1)
ws.freeze_panes = 'A2'
page_setup(ws)

# ---------- 04_出典一覧 ----------
ws = wb.create_sheet('04_出典一覧')
headers = ['出典 ID', '原題', '文書日付', '取得方法', 'URL', '主な参照箇所']
widths = [9, 46, 22, 13, 62, 70]
style_header(ws, headers, widths)
for i, row in enumerate(sources, start=2):
    sid, title, date, howx, url, note = row
    ws.cell(row=i, column=1, value=sid).font = F_MONO
    ws.cell(row=i, column=2, value=title).font = F_SMALL
    ws.cell(row=i, column=3, value=date).font = F_SMALL
    ws.cell(row=i, column=4, value=howx).font = F_SMALL
    c = ws.cell(row=i, column=5, value=url)
    if url:
        c.hyperlink = url
        c.font = Font(name='Consolas', size=9, color='2B6CB0', underline='single')
    ws.cell(row=i, column=6, value=note).font = F_SMALL
    for j in range(1, 7):
        cc = ws.cell(row=i, column=j)
        cc.border = BOX
        cc.alignment = CEN if j in (1, 3, 4) else TOP
        if i % 2 == 0 and j != 5:
            cc.fill = ALT_FILL
ws.auto_filter.ref = 'A1:F{}'.format(len(sources) + 1)
ws.freeze_panes = 'C2'
page_setup(ws)

wb.active = 0
wb.save(OUT)
print('written:', OUT)
print('  パラメータ:', len(rows), '／ 区分:', len(cats), '／ 要確認:', len(flagged), '／ 出典:', len(sources))
