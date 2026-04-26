from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = Workbook()
sheet = wb.active
sheet.title = "名刺情報"

headers = ['No.', '会社名', '部門', '職位', '名前', '住所', '電話', 'メール']
sheet.append(headers)

header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_font = Font(bold=True, color='FFFFFF', size=11)

for cell in sheet[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

data = [
    [1, '株式会社山田商事', '営業部', '部長', '山田 太郎', '東京都千代区丸の内91-2-3', '03-1234-5678', 'taro@yamada-shoji.co.jp'],
    [2, '株式会社ヨーデータラボ', '研究開発部', '研究員', '松本 理恵', '', '03-5555-2324', 'me-matsumoto@futurelok.co.jp'],
    [3, '株式会社丸山機械', '製造部', '部長', '丸山 誠治', '', '', 'koji-maruyama-komatsu.jp'],
    [4, '株式会社スターデザイン', '', 'アートディレクター', '中村 あゆみ', '', '03-7123-0530-31', 'ayu.nakamura@stardesign.co.jp'],
    [5, '社会福祉法人あおぞら', '介護部', '主任', '井 雅 太', '兵庫県市中央区北野32-33', '076-777-8888', 'yuta.inouzo@ozora.jp'],
    [6, '株式会社ノースウィンド', '物流部', '部長代理', '木村 真理子', '〒860-0011', '092-9999-0000', 'mariko.kimura@nwind.co.jp'],
    [7, '合同会社デジタルクラフト', '', 'Webデザイナー', '林大地', '東京都渋谷区道玄坂36-37-33', '03-2322-3333', 'daichi@digitalcraft.jp'],
    [8, '株式会社サラダファーム', '農業営業', '営業', '斎藤 和也', '和歌山県高砂町7-50-40', '0823-3333-1111', 'kazuya.kakat.co.jp'],
    [9, '一般社団法人日本IT推進協会', '事務局', '事業局長', '山口 恵美', '東京都都市区東1-42-43', '0120-7765-7777', 'emi-yamaguchi@jimary.or.jp'],
    [10, '株式会社リバーサイドホテル', '', 'フロント部長', '清水 翔太', '静岡県静岡市駿河区梅ヶ島町44-45', '0557-8999-0000', 'shota.shimizu@riverside-hotel.co.jp'],
    [11, '有限会社ムーンライト出版', '編集部', '編集長', '藤田 奈々', '東京都新宿区新宿1-46-47', '03-0000-1111', 'nana.fujita@moonlight-pub.jp'],
    [12, '合同会社おおきなブリッジ', '営業部', '営業', '佐藤 美咲', '', '0284-9000-1111', 'misaki-sato@nobridge.jp'],
    [13, '株式会社グリーンフォレスト', '営業部', '営業', '鈴木 健', '福岡県福岡市中央区6-8-9', '', 'ken.suzuki@greenforest.co.jp'],
    [14, '社団法人キャリアトレイ', '', '', '田中 花子', '', '', 'hanako.tanaka@careertraiy.jp'],
    [15, '株式会社サンライズ電機', '技術部', '営業', '高橋 誠', '〒060-0042-1', '011-567-0001', 'masakazu.takahashi@sunrise-denki.co.jp'],
    [16, 'NPO法人みらい教育', '事業部', '教務', '渡辺 裕子', '〒606-0834-4', '075-7760-0000', 'yuko.watanabe@mirai-edu.org'],
    [17, '株式会社オーシャンフーズ', '', '品質管理マネージャー', '伊藤 大輝', '〒272-0012', '047-2019-1111', 'daiki.itou@oceanfoods.co.jp'],
    [18, '合同会社クラウドテスト', '', 'CTO', '小林 拓也', '東京都江戸川区花与自18-19-20', '03-3333-2345', 'hiroya.kobayashi@cloudtest.io'],
    [19, '株式会社和風堂', '販売部', '店長', '加藤 さくら', '奈良県奈良市三条町21-22', '0742-9012-3456', 'sakura.kato@wafudo.co.jp'],
    [20, '医療法人八幡会', '事務部', '事務長', '吉田 正明', '広島県広島市松原23-24', '0823-4357', 'masaaki.yoshida@koukoushi.or.jp'],
]

border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

for row_idx, row_data in enumerate(data, 2):
    sheet.append(row_data)
    for cell in sheet[row_idx]:
        cell.border = border
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

for header_cell in sheet[1]:
    header_cell.border = border

sheet.column_dimensions['A'].width = 5
sheet.column_dimensions['B'].width = 20
sheet.column_dimensions['C'].width = 15
sheet.column_dimensions['D'].width = 18
sheet.column_dimensions['E'].width = 12
sheet.column_dimensions['F'].width = 22
sheet.column_dimensions['G'].width = 16
sheet.column_dimensions['H'].width = 28

sheet.row_dimensions[1].height = 25

wb.save('business_cards.xlsx')
print("✓ business_cards.xlsx が作成されました")
