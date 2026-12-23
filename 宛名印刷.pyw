#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
宛名印刷.pyw (用紙設定プリセット対応版)
================================================================
起動すると、いつものネットワークフォルダ(宛名データ入れ)から
自動でファイルを読み込みます。右側の枠にExcelファイルやフォルダを
ドラッグ&ドロップして追加することもできます。

左側の一覧で氏名・住所の抽出結果を確認・その場で修正してから、
下の青いボタンで宛名のファイル(WordまたはPDF)を作成します。
出力様式(Word / PDF)は「用紙設定...」の「レイアウト種別」の右隣で切り替えられます。

■ 「使い方」の画像
    説明画像は、このファイルの中に埋め込まれています。差し替えたいときは、
    アプリと同じ場所に help_images フォルダを作り、同じ名前のPNG
    (例: main_overview.png)を置くと、そちらが優先して表示されます。

■ 1ファイルから作る宛名の数(「枠」)
    一覧の見出し「枠 ▼」を左クリックまたは右クリックして、
    1つ(依頼先のみ) / 2つ(報告書、請求書) / 3つ(すべて) から選べます。

■ 用紙設定
    「用紙設定...」ボタンから、面数・1片のサイズ・余白・フォントなどを
    図を見ながら変更できます。名前を付けて複数のプリセットとして
    保存しておき、後からいつでも呼び出せます。
    設定・プリセットはすべて atena_seal_settings.json に保存されます。
    保存先はこのPCのユーザー領域(%APPDATA%\\宛名印刷\\)です。アプリを
    同じPC内で移動しても、設定はそのまま使われます。
    (旧版でアプリと同じフォルダに保存していた設定は、初回起動時に自動で
    引き継がれます。%APPDATA%が使えない環境では、従来どおりアプリと
    同じフォルダに保存します。)

■ 必要なライブラリ(初回のみ)
    pip install openpyxl python-docx reportlab tkinterdnd2
    (python-docx は Word出力、reportlab は PDF出力に使います。使う方だけでも動きます)
    (tkinterdnd2が無い場合でも動きますが、ドラッグ&ドロップは使えません)
    (.xls形式も使う場合は xlrd も追加: pip install xlrd)
"""

import sys
import glob
import os
import json
import re
import threading
import subprocess
import platform
import shutil
import tempfile
import time

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, scrolledtext, ttk, simpledialog

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

from usage_images import USAGE_IMAGES

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:
    DND_AVAILABLE = False


# ==================================================================
# 既定の入力フォルダ・出力ファイル
# ==================================================================
# アプリの実体(.pywファイル、またはexe化した場合は.exe本体)が置かれているフォルダ。
# PyInstallerでexe化すると __file__ は実行時展開用の一時フォルダ(_MEIxxxxx)を
# 指してしまい、そこには「宛名データ入れ」フォルダは存在しない(exeを
# 起動するたびに作られては消える一時フォルダのため)。そのため、exe化して
# いる場合は sys.executable(実際の.exeファイルの場所)を基準にする。
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 現在のフォルダ内にある「宛名データ入れ」
DEFAULT_INPUT_DIR = os.path.join(
    BASE_DIR,
    "宛名データ入れ"
)

# 出力様式(アプリ共通の設定。用紙設定のプリセットには含めない)
OUTPUT_FORMAT_LABELS = {"docx": "Word(.docx)", "pdf": "PDF(.pdf)"}
OUTPUT_FORMAT_LABELS_REV = {v: k for k, v in OUTPUT_FORMAT_LABELS.items()}
OUTPUT_FORMAT_EXT = {"docx": ".docx", "pdf": ".pdf"}
DEFAULT_OUTPUT_FORMAT = "docx"
DEFAULT_OUTPUT_BASENAME = "宛名印刷"


def default_output_path(fmt):
    """現在のフォルダ内に「宛名印刷.docx」または「宛名印刷.pdf」を出力する"""
    return os.path.join(BASE_DIR, DEFAULT_OUTPUT_BASENAME + OUTPUT_FORMAT_EXT.get(fmt, ".docx"))


DEFAULT_OUTPUT_FILE = default_output_path(DEFAULT_OUTPUT_FORMAT)

# 「使い方」ボタンで表示するテキスト
USAGE_TEXT = """\
【宛名印刷 の使い方】
■ 基本の流れ
①データ読み込み
　　＜A＞
 　　1. 「宛名データ入れ読込」を押し、確認で「はい」を選ぶと、このアプリと
　　　同じ場所に「宛名データ入れ」フォルダができます(初回のみ)。
 　　2. 受注業務連絡票のExcelファイル(.xlsx / .xlsm / .xls)を
    　　そのフォルダに入れます。
 　　3. もう一度「宛名データ入れ読込」を押すと、フォルダ内のファイルが読み込まれ、
   　　 左側の一覧に氏名・住所が表示されます。

　　＜B＞
 　　・右側の「ここにExcelファイルまたはフォルダをドラッグ＆ドロップ」枠に
　　　ファイルやフォルダをドラッグ&ドロップして追加もできます。

　　＜C＞
　　 ・メニュー欄の「ファイル読込」「フォルダごと読込」ボタンから
　　　指定したファイルを追加できます。

②データ確認・編集
 　　・ 一覧の内容とプレビューを確認し、必要なら一覧内の「氏名」「住所」を
　　　ダブルクリックし修正します。

③印刷
　　・出力ファイルの保存先を設定し青い「宛名印刷」ボタンを押す
　　　と、ファイル(WordまたはPDF。用紙設定の「出力様式」で選べます)が
　　　作成されて自動で開きます。

■ ボタンの説明
 ・宛名データ入れ読込 … 「宛名データ入れ」フォルダの中身を読み込む(フォルダが無ければ作成を確認)
 ・ファイル読込 / フォルダごと読込 … 任意の場所のファイル・フォルダを選択し読み込む
 ・クリア … 読み込んだ一覧を空にする
 ・用紙設定... … 文字の設定(フォント・サイズ・氏名/住所の配置)、シール(または封筒・印刷枠)の設定を変更
   (名前を付けてプリセット保存できます。封筒サイズにも対応)
 ・テーマ … 画面の配色を、名前と簡易モックを見て選ぶ(すぐに切り替わり、作業中の内容はそのまま)
 ・使い方 … この説明を表示

■ 一覧表示の見方と修正
 ・「状態」が OK の行は、そのまま印刷されます。
 ・「状態」にエラーが出ている行は、確認が必要です。
   状態欄をダブルクリックすると、エラー内容の全文が表示されます。
 ・氏名・住所の欄はダブルクリックすると、その場で修正できます。
 ・行のどこかでを右クリックすると「住所をコピー」「住所を削除」ができます。
 ・「+ 空白の住所を追加」で空の行を追加し、手入力もできます。
 ・一覧の見出し「枠 ▼」を左クリック、または右クリックすると、メニューが開きます。
   - 1つ(依頼先のみ) … 依頼先の氏名(依頼先+担当者)と、依頼先の住所
   - 2つ(報告書、請求書) … 報告書の送付先と、請求書の送付先
   - 3つ(すべて) … 依頼先 → 報告書 → 請求書 の順に3つ


■ 出力様式(Word / PDF)
 ・「用紙設定...」の「レイアウト種別」の右隣にある「出力様式」で、出力するファイルの形式を選びます。
   - Word(.docx) … 従来どおり。WordやLibreOfficeなど、.docxを開けるアプリが必要です。
   - PDF(.pdf)   … Word等のOfficeが入っていないPCでも、PDFビューア(Edge・
                    Adobe Readerなど)があれば開いて印刷できます。
 ・出力様式はこのPC共通の設定で、プリセットには含まれません。
   切り替えると、出力ファイル欄の拡張子(.docx / .pdf)も自動で変わります。
 ・PDFを印刷するときは、印刷画面で「拡大/縮小なし(実際のサイズ)」を選んでください。
   「用紙に合わせる」などにすると、シールの位置がずれます。
 ・PDFの文字は、設定のフォント名と同じフォントをこのPCから探して埋め込みます。
   見つからない場合は、代替のフォントで出力し、ログ欄にお知らせを出します。
 ・PDFは、開くアプリによる配置の崩れが出にくい反面、Word出力とまったく同じ位置には
   ならないことがあります。初めて使うときは、普通紙に試し刷りして位置を確認し、
   ずれていれば用紙設定の「上余白」などで調整してください。

■ 氏名・住所の配置とインデント(用紙設定)
 ・「用紙設定...」の中で、「住所」と「氏名」それぞれについて、
   配置(左寄せ / 中央 / 右寄せ)とインデント(pt)を指定できます。
 ・インデントの意味:
   - 左寄せ … 左端から空ける量
   - 右寄せ … 右端から空ける量
   - 中央   … 左右それぞれから空ける量(中央位置は変わらず、折り返しの幅だけ狭くなります)
 ・初期設定は 住所=左寄せ・21pt、氏名=中央・0pt です(従来と同じ)。
 ・宛名シール・封筒の両方に反映され、右下の実寸プレビューにも反映されます。
 ・プリセットに保存すると、配置とインデントも一緒に保存されます。

■ 用紙設定の画面の見方
 ・上の「レイアウト種別」で「宛名シール」か「封筒」を選びます。
 ・「レイアウト種別」の右隣の「出力様式」で、Word(.docx)かPDF(.pdf)を選びます。
 ・宛名シールの場合:「文字の設定」→「シール設定」の順に並んでいます。
   - 文字の設定 … フォント(一覧から選択)、文字サイズ、住所・氏名の配置とインデント
   - シール設定 … 面数、1片の幅・高さ、上余白、下余白の安全マージン
 ・封筒の場合:「文字の設定」→「封筒の設定」→「印刷枠設定」の順に並んでいます。
   - 封筒の設定 … 封筒の幅・高さ、印刷可能範囲の左右マージン
   - 印刷枠設定 … 住所氏名の印刷枠の幅・高さ、上辺から印刷枠までの長さ(mm)
 ・封筒では、郵便番号つきの住所と氏名が、印刷枠の上端から文字サイズに合わせた
   行の高さで上から詰めて印字されます(枠の高さの中で均等には割り振りません)。
 ・「上辺から印刷枠までの長さ」を変えると、印字全体が上下に動きます。

■ 用紙設定プリセットの作り方
 プリセットは、用紙設定の内容に名前を付けて保存しておき、後から呼び出せる機能です。
 1. 「用紙設定...」を開きます。
 2. 「レイアウト種別」で「宛名シール」または「封筒」を選びます。
 3. プリセット欄で近い内容のプリセット(既定値・長形3号・角形2号など)を選ぶと、
    その値が入力欄に読み込まれます。
 4. フォント・サイズ・配置・寸法などを、使いたい内容に書き換えます。
 5. 「名前を付けて保存」を押し、プリセット名(例:A-ONE 72421 / 長形3号 左寄せ)を入力します。
 6. 保存したプリセットは、同じレイアウト種別を選んだときのプリセット欄に表示されます。
 7. 今回の印刷に使うには、「OK(保存)」を押して設定を反映します。
    (プリセットの保存だけでは、現在の設定は変わりません)
 ・同じ名前で保存すると上書きされます。
 ・不要なプリセットは、プリセット欄で選んで「削除」を押します。
   (既定値・長形3号・角形2号は、削除しても次回起動時に元に戻ります)
 ・プリセットには、文字の設定(配置・インデント含む)と寸法が保存されます。
   「枠」の数の選択と、1枚目のスキップ指定は含まれません。
 ・プリセットは atena_seal_settings.json に保存されます(保存先は「用紙設定について」を参照)。

■ 受注業務連絡票(OZ-151〜156)の読み取りルール
 ・1つのファイルの中で記入のあるシートは、シートごとに別データになります。
   (ファイル列に「ファイル名 [シート名]」と表示されます)
 ・報告先・請求先それぞれ「宛名」の行は使わず、「送付先」の行の
   チェック(■)で判断します。
   - 依頼先に■ … 氏名は「依頼先」+「担当者」、住所は「依頼先住所」
   - その他に■ … 氏名は「送付先」行の自由記入欄、住所はその下の住所欄
 ・次の場合は「状態」にエラーが表示されるので、内容を確認してください。
   - 依頼先・その他のどちらにも■がない(未選択)
   - 依頼先・その他の両方に■がある(二重選択)
   - 依頼先に■があるのに、自由記入欄にも文字が入っている
   - その他に■があるのに、自由記入欄や住所欄が空
 ・電話番号(TEL以降)は住所に含まれません。

■ 用紙設定について
 ・設定・プリセットは atena_seal_settings.json に保存されます。
   保存先は、このPCのユーザー領域の「宛名印刷」フォルダです。
   (通常は C:\\Users\\<ユーザー名>\\AppData\\Roaming\\宛名印刷\\)
 ・アプリ(.pyw / exe)を同じPC内で別の場所へ移動しても、設定・プリセットは
   そのまま使われます。PCごと・Windowsのユーザーごとに別々に保存されます。
 ・旧版で、アプリと同じフォルダに atena_seal_settings.json がある場合は、
   初回の起動時に自動でコピーして引き継ぎます(元のファイルはそのまま残ります)。
 ・別のPCへ設定を移したいときは、上記フォルダの atena_seal_settings.json を
   コピーしてください。
 ・「宛名データ入れ」フォルダ、help_images、icon.ico は、
   従来どおりアプリと同じ場所を基準にします(アプリを移動するときは、
   「宛名データ入れ」フォルダも一緒に移動してください)。
 ・%APPDATA% が使えない環境では、従来どおりアプリと同じフォルダに保存します。
"""
# ------------------------------------------------------------------
# 判定セルと、■/□それぞれの場合に読み取るセル位置(ラベル1・ラベル2)
# ------------------------------------------------------------------
FLAG_CELL_1 = "G39"
CELL_RULES_1 = {
    "■": {"氏名セル": ["G11", "G14"], "住所セル": ["G12", "G13"]},
    "□": {"氏名セル": ["Q39"],        "住所セル": ["G40"]},
}

FLAG_CELL_2 = "G42"
CELL_RULES_2 = {
    "■": {"氏名セル": ["G11", "G14"], "住所セル": ["G12", "G13"]},
    "□": {"氏名セル": ["Q42"],        "住所セル": ["G43"]},
}

PAGE_WIDTH_MM = 210
PAGE_HEIGHT_MM = 297

DEFAULT_SETTINGS = {
    "layout_mode": "label",  # "label"=宛名シール(グリッド) / "envelope"=封筒(郵便番号のみ)
    "label_cols": 2,
    "label_rows": 5,
    "label_width_mm": 96.5,
    "label_height_mm": 44.5,
    "margin_top_mm": 23.0,
    "print_safety_mm": 0.5,
    "font_name": "游ゴシック",
    "font_size_pt": 10.5,
    # ---- 氏名・住所の配置(宛名シール・封筒共通) ----
    "addr_align": "left",      # "left" / "center" / "right"
    "addr_indent_pt": 21.0,
    "name_align": "center",
    "name_indent_pt": 0.0,
    # ---- 封筒モード用 ----
    "envelope_width_mm": 120.0,   # 既定は長形3号(縦型)
    "envelope_height_mm": 235.0,
    "envelope_margin_left_mm": 8.0,   # 印刷可能範囲を確保する左マージン(プリンター警告防止+右へ3mm補正)
    "envelope_margin_right_mm": 5.0,  # 印刷可能範囲を確保する右マージン
    "envelope_content_width_mm": 53.5,   # 住所氏名の印字枠の幅(封筒中央に配置)
    "envelope_content_height_mm": 102.0, # 住所氏名の印字枠の高さ
    "envelope_content_top_mm": 81.2,     # 封筒の上辺から印字枠までの長さ
    "envelope_font_name": "游ゴシック",     # 封筒の郵便番号・住所・氏名のフォント
    "envelope_font_size_pt": 12.0,          # 封筒の住所・氏名の文字サイズ
}

# 封筒の住所・氏名の行の高さ(文字サイズに対する倍率)。上から詰めて印字する
ENVELOPE_LINE_HEIGHT_RATIO = 1.3

# フォント選択欄で先頭に並べる候補(インストールされているものだけ表示)
PREFERRED_FONTS = [
    "游ゴシック", "游明朝", "メイリオ", "MS ゴシック", "MS 明朝", "MS Pゴシック",
    "MS P明朝", "BIZ UDゴシック", "BIZ UD明朝", "BIZ UDPゴシック", "BIZ UDP明朝",
    "HG丸ｺﾞｼｯｸM-PRO", "UD デジタル 教科書体 N-R",
]

# 配置の選択肢
ALIGN_LABELS = {"left": "左寄せ", "center": "中央", "right": "右寄せ"}
ALIGN_LABELS_REV = {v: k for k, v in ALIGN_LABELS.items()}

# 「枠」: 1つのExcel(シート)から作る宛名の数
SLOT_MODE_LABELS = {
    1: "1つ(依頼先のみ)",
    2: "2つ(報告書、請求書)",
    3: "3つ(すべて)",
}
SLOT_KEYS_BY_MODE = {
    1: ["label0"],
    2: ["label1", "label2"],
    3: ["label0", "label1", "label2"],
}
SLOT_DISPLAY = {"label0": "依頼先", "label1": "報告書", "label2": "請求書"}
DEFAULT_SLOT_MODE = 2

SUPPORTED_EXTS = [".xlsx", ".xlsm", ".xls"]
SETTINGS_FILENAME = "atena_seal_settings.json"
SETTINGS_DIRNAME = "宛名印刷"  # %APPDATA% の下に作る設定用フォルダ名
ICON_FILENAME = "icon.ico"


def _script_dir():
    """アプリ本体(.pyw / exe)のあるフォルダ。旧版の設定ファイルの場所であり、
    現在は %APPDATA% が使えない場合の設定ファイルの置き場所でもある。
    上で計算済みのBASE_DIRと同じ考え方なので、それをそのまま使う。"""
    return BASE_DIR


def _resource_dir():
    """アイコン等、同梱した読み取り専用リソースを探す場所。
    PyInstallerの--onefileでexe化した場合、実行時に一時フォルダ(_MEIPASS)へ
    展開されるため、そちらを優先的に見る。"""
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return _script_dir()


def get_legacy_settings_path():
    """旧版(v1.0.1以前)の設定ファイルの場所(アプリと同じフォルダ)。"""
    return os.path.join(_script_dir(), SETTINGS_FILENAME)


def get_settings_path():
    """設定ファイル(atena_seal_settings.json)の場所。
    %APPDATA%\\宛名印刷\\ に保存するので、アプリ本体を同じPC内で移動しても
    設定はそのまま使われる。%APPDATA% が使えない環境では、従来どおりアプリと
    同じフォルダを使う。"""
    appdata = os.environ.get("APPDATA")
    if appdata:
        return os.path.join(appdata, SETTINGS_DIRNAME, SETTINGS_FILENAME)
    return get_legacy_settings_path()


def migrate_legacy_settings():
    """新しい保存先に設定ファイルがまだ無く、旧版の設定ファイル(アプリと同じ
    フォルダ)がある場合は、新しい保存先へコピーして引き継ぐ。元のファイルは
    消さない。失敗しても起動の妨げにならないよう、例外は握りつぶす。"""
    try:
        new_path = get_settings_path()
        old_path = get_legacy_settings_path()
        if os.path.abspath(new_path) == os.path.abspath(old_path):
            return
        if os.path.exists(new_path) or not os.path.isfile(old_path):
            return
        os.makedirs(os.path.dirname(new_path), exist_ok=True)
        shutil.copy2(old_path, new_path)
    except Exception:
        pass


def get_icon_path():
    return os.path.join(_resource_dir(), ICON_FILENAME)


def legacy_envelope_top_mm(settings):
    """「上辺から印字枠までの長さ」が未設定の設定に対し、従来の自動配分
    (印字枠の外側の余白を上65%:下35%で配分)と同じ位置になる値を返す。"""
    page_h = settings.get("envelope_height_mm", 235.0)
    remaining = max(10.0, page_h - 8.0)
    content_h = settings.get("envelope_content_height_mm", remaining * 0.45)
    content_h = max(10.0, min(remaining, content_h))
    return round(max(0.0, remaining - content_h) * 0.65, 1)


def _builtin_presets():
    """組み込みの既定プリセット(用紙のプリセット欄から選べるようにする)"""
    label_default = dict(DEFAULT_SETTINGS)
    label_default["layout_mode"] = "label"

    env_base = dict(DEFAULT_SETTINGS)
    env_base["layout_mode"] = "envelope"

    BOTTOM_SAFETY_MM = 8.0

    # 長形3号: 印字枠の幅は入力可能幅の2/3、高さは従来どおりの目安(45%)
    chou3 = dict(env_base)
    chou3["envelope_width_mm"] = 120.0
    chou3["envelope_height_mm"] = 235.0
    chou3_usable_w = chou3["envelope_width_mm"] - chou3["envelope_margin_left_mm"] - chou3["envelope_margin_right_mm"]
    chou3_remaining_h = chou3["envelope_height_mm"] - BOTTOM_SAFETY_MM
    chou3["envelope_content_width_mm"] = round(chou3_usable_w * 2 / 3, 1)
    chou3["envelope_content_height_mm"] = round(chou3_remaining_h * 0.45, 1)
    chou3["envelope_content_top_mm"] = legacy_envelope_top_mm(chou3)

    # 角形2号: 印字枠の幅は入力可能幅の1/2(これでOK)
    kaku2 = dict(env_base)
    kaku2["envelope_width_mm"] = 240.0
    kaku2["envelope_height_mm"] = 332.0
    kaku2_usable_w = kaku2["envelope_width_mm"] - kaku2["envelope_margin_left_mm"] - kaku2["envelope_margin_right_mm"]
    kaku2_remaining_h = kaku2["envelope_height_mm"] - BOTTOM_SAFETY_MM
    kaku2["envelope_content_width_mm"] = round(kaku2_usable_w / 2, 1)
    kaku2["envelope_content_height_mm"] = round(kaku2_remaining_h * 0.45, 1)
    kaku2["envelope_content_top_mm"] = legacy_envelope_top_mm(kaku2)

    return {
        "既定値": label_default,
        "長形3号(封筒)": chou3,
        "角形2号(封筒)": kaku2,
    }


BUILTIN_PRESET_ORDER = {
    "label": ["既定値"],
    "envelope": ["長形3号(封筒)", "角形2号(封筒)"],
}


# 読み込めなかった設定ファイルを退避もできなかったときは True。
# このあいだは保存を止めて、元のファイルを上書きしないようにする。
_settings_save_blocked = False


def set_aside_broken_settings(path):
    """壊れた設定ファイルを別名にして残す。戻り値は退避先(できなければ None)。"""
    stem, ext = os.path.splitext(path)
    backup = f"{stem}.broken-{time.strftime('%Y%m%d-%H%M%S')}{ext}"
    try:
        os.replace(path, backup)
    except OSError:
        return None
    return backup


def load_store():
    """設定ファイルから { current: {...}, presets: {名前: {...}, ...} } を読み込む"""
    global _settings_save_blocked
    _settings_save_blocked = False
    migrate_legacy_settings()
    path = get_settings_path()
    broken = unreadable = False
    store = {"current": dict(DEFAULT_SETTINGS), "presets": {}, "slot_mode": DEFAULT_SLOT_MODE,
             "output_format": DEFAULT_OUTPUT_FORMAT, "theme": DEFAULT_THEME}
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                raise ValueError("設定ファイルの形式が違います")
            if isinstance(data, dict) and data.get("output_format") in OUTPUT_FORMAT_EXT:
                store["output_format"] = data["output_format"]
            if data.get("theme") in THEMES:
                store["theme"] = data["theme"]
            if isinstance(data, dict) and "current" in data:
                for k in DEFAULT_SETTINGS:
                    if k in data["current"]:
                        store["current"][k] = data["current"][k]
                if "envelope_content_top_mm" not in data["current"]:
                    store["current"]["envelope_content_top_mm"] = legacy_envelope_top_mm(store["current"])
                if isinstance(data.get("presets"), dict):
                    store["presets"] = data["presets"]
                if data.get("slot_mode") in SLOT_KEYS_BY_MODE:
                    store["slot_mode"] = data["slot_mode"]
            elif isinstance(data, dict):
                # 旧形式(設定のみのフラットな辞書)との互換用
                for k in DEFAULT_SETTINGS:
                    if k in data:
                        store["current"][k] = data[k]
                if "envelope_content_top_mm" not in data:
                    store["current"]["envelope_content_top_mm"] = legacy_envelope_top_mm(store["current"])
        except OSError:
            # ファイルは壊れていないかもしれないので、そのまま残す
            unreadable = True
        except Exception:
            broken = True
    # 封筒タイプの既定プリセットが無ければ追加しておく(ユーザーが同名で
    # 保存し直した場合はそちらを優先し、上書きしない)
    for name, preset in _builtin_presets().items():
        if name not in store["presets"]:
            store["presets"][name] = preset

    # "load_warning" は起動時に一度表示するだけの文章(App が取り出すので保存されない)
    backup = set_aside_broken_settings(path) if broken else None
    if backup:
        store["load_warning"] = (
            "設定ファイルが壊れていたため、初期設定で起動しました。\n"
            f"元のファイルは次の名前で残しています。\n{backup}")
        try:
            save_store(store)
        except OSError:
            pass
    elif broken or unreadable:
        _settings_save_blocked = True
        store["load_warning"] = (
            "設定ファイルを読み込めなかったため、初期設定で起動しました。\n"
            "元のファイルを守るため、今回は設定を保存しません。\n"
            f"{path}")
    return store


def save_store(store):
    """一時ファイルに書き終えてから入れ替える(途中で失敗しても元のファイルは残る)。"""
    if _settings_save_blocked:
        raise OSError("起動時に設定ファイルを読み込めなかったため、保存を止めています")
    path = get_settings_path()
    folder = os.path.dirname(path)
    os.makedirs(folder, exist_ok=True)
    data = {k: v for k, v in store.items() if k != "load_warning"}
    fd, tmp = tempfile.mkstemp(prefix=SETTINGS_FILENAME + ".", suffix=".tmp", dir=folder)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ==================================================================
# 抽出ロジック(従来のmake_labels.pyと同じ)
# ==================================================================
def normalize_text(v):
    if v is None:
        return ""
    s = str(v)
    m = re.search(r"℡|(?<![A-Za-zＡ-Ｚａ-ｚ])TEL", s, re.IGNORECASE)
    if m:
        s = s[:m.start()]
    return s.strip()


def zenkaku_space_to_newline(s):
    return s.replace("\u3000", "\n").strip()


# ------------------------------------------------------------------
# 郵便番号抽出(住所欄の文字列に含まれる「〒123-4567」等から抽出)
# ------------------------------------------------------------------
_ZENKAKU_DIGITS = "".join(chr(0xFF10 + i) for i in range(10))
_HANKAKU_DIGITS = "0123456789"
_DIGIT_TRANS = str.maketrans(_ZENKAKU_DIGITS, _HANKAKU_DIGITS)
_POSTAL_RE = re.compile(r"(\d{3})\s*-?\s*(\d{4})")


def _normalize_postal_text(text):
    t = text.translate(_DIGIT_TRANS)
    t = t.replace("－", "-").replace("−", "-").replace("ー", "-").replace("‐", "-")
    return t


def extract_postal_code(text):
    """住所などの文字列から郵便番号(3桁, 4桁)のタプルを抽出する。見つからなければNone。"""
    if not text:
        return None
    t = _normalize_postal_text(text)
    m = _POSTAL_RE.search(t)
    if not m:
        return None
    return m.group(1), m.group(2)


def split_postal_and_address(text):
    """住所文字列から郵便番号を抽出しつつ、郵便番号(と直前の〒マーク)を取り除いた
    住所文字列も返す。戻り値: (郵便番号タプル or None, 郵便番号を除いた住所文字列)"""
    if not text:
        return None, text
    t = _normalize_postal_text(text)
    m = _POSTAL_RE.search(t)
    if not m:
        return None, text
    postal = (m.group(1), m.group(2))
    pre = t[:m.start()]
    pre = re.sub(r"〒\s*$", "", pre)
    remaining = pre + t[m.end():]
    lines = [ln.strip() for ln in remaining.split("\n")]
    lines = [ln for ln in lines if ln]
    return postal, "\n".join(lines)


# ==================================================================
# OZ-151〜156(受注業務連絡票)様式 対応
# ------------------------------------------------------------------
# 1ブック内に複数シート(OZ-151/152/153/154/156、OZ-151六価クロム用等)を
# 持つ様式。どのシートが実際に記入されているかをOZ番号と記載セル位置の
# 組み合わせで判定し、報告先(label1)・請求先(label2)の宛名/住所を抽出する。
# ==================================================================
_OZ_CHECK = "■"
_OZ_UNCHECK = "□"


def _iter_sheet_cellfuncs(path):
    """(シート名, cellfunc)のイテレータを返す。cellfunc(r, c)は0始まりの
    行・列を受け取り、正規化済みの文字列を返す(空なら'')。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        wb = load_workbook(path, data_only=True, keep_vba=(ext == ".xlsm"))
        for ws in wb.worksheets:
            def cellfunc(r, c, _ws=ws):
                v = _ws.cell(row=r + 1, column=c + 1).value
                if v is None or v == "":
                    return ""
                return normalize_text(v)
            yield ws.title, cellfunc
    elif ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise ImportError(
                ".xlsファイルを読むには xlrd が必要です。"
                "コマンドで `pip install xlrd` を実行してから、もう一度試してください。"
            )
        book = xlrd.open_workbook(path)
        for sheet in book.sheets():
            def cellfunc(r, c, _sheet=sheet):
                if r < 0 or r >= _sheet.nrows or c < 0 or c >= _sheet.ncols:
                    return ""
                v = _sheet.cell_value(r, c)
                if v == "":
                    return ""
                if isinstance(v, float) and v.is_integer():
                    v = int(v)
                return normalize_text(v)
            yield sheet.name, cellfunc
    else:
        raise ValueError(f"未対応のファイル形式です: {ext}")


# シート判定(OZ番号の値 + そのセル位置) と、各項目の座標(0始まり行,列)
OZ_TEMPLATES = [
    {
        "key": "OZ-151", "match": lambda g: g(0, 38) == "ＯＺ－１５１",
        "raise_name": (6, 5), "raise_addr": (7, 5), "raise_contact": (9, 5),
        "blocks": {
            "report": {"name_flag": ((39, 5), (39, 10)), "name_area": (range(39, 40), range(15, 45)),
                       "dept_flag": ((40, 5), (40, 10)), "dept_area": (range(40, 41), range(15, 45)),
                       "addr_area": (range(41, 42), range(5, 45))},
            "billing": {"name_flag": ((42, 5), (42, 10)), "name_area": (range(42, 43), range(15, 31)),
                        "dept_flag": ((43, 5), (43, 10)), "dept_area": (range(43, 44), range(15, 31)),
                        "addr_area": (range(44, 45), range(5, 45))},
        },
    },
    {
        "key": "OZ-151六価クロム", "match": lambda g: g(4, 39) == "ＯＺ－１５１",
        "raise_name": (10, 6), "raise_addr": (11, 6), "raise_contact": (13, 6),
        "blocks": {
            "report": {"name_flag": ((37, 6), (37, 11)), "name_area": (range(37, 38), range(16, 46)),
                       "dept_flag": ((38, 6), (38, 11)), "dept_area": (range(38, 39), range(16, 46)),
                       "addr_area": (range(39, 40), range(6, 46))},
            "billing": {"name_flag": ((40, 6), (40, 11)), "name_area": (range(40, 41), range(16, 32)),
                        "dept_flag": ((41, 6), (41, 11)), "dept_area": (range(41, 42), range(16, 32)),
                        "addr_area": (range(42, 43), range(6, 46))},
        },
    },
    {
        "key": "OZ-152", "match": lambda g: g(0, 29) == "ＯＺ－１５２",
        "raise_name": (6, 6), "raise_addr": (7, 6), "raise_contact": (9, 6),
        "blocks": {
            "report": {"name_flag": ((28, 6), (28, 10)), "name_area": (range(28, 29), range(15, 36)),
                       "dept_flag": ((29, 6), (29, 10)), "dept_area": (range(29, 30), range(15, 36)),
                       "addr_area": (range(30, 31), range(6, 38))},
            "billing": {"name_flag": ((31, 6), (31, 10)), "name_area": (range(31, 32), range(15, 25)),
                        "dept_flag": ((32, 6), (32, 10)), "dept_area": (range(32, 33), range(15, 25)),
                        "addr_area": (range(33, 34), range(6, 38))},
        },
    },
    {
        "key": "OZ-153", "match": lambda g: g(0, 29) == "ＯＺ－１５３",
        "raise_name": (6, 6), "raise_addr": (7, 6), "raise_contact": (9, 6),
        "blocks": {
            "report": {"name_flag": ((37, 6), (37, 10)), "name_area": (range(37, 38), range(15, 36)),
                       "dept_flag": ((38, 6), (38, 10)), "dept_area": (range(38, 39), range(15, 36)),
                       "addr_area": (range(39, 40), range(6, 38))},
            "billing": {"name_flag": ((40, 6), (40, 10)), "name_area": (range(40, 41), range(15, 25)),
                        "dept_flag": ((41, 6), (41, 10)), "dept_area": (range(41, 42), range(15, 25)),
                        "addr_area": (range(42, 43), range(6, 38))},
        },
    },
    {
        "key": "OZ-154", "match": lambda g: g(0, 29) == "ＯＺ－１５４",
        "raise_name": (6, 6), "raise_addr": (7, 6), "raise_contact": (9, 6),
        "blocks": {
            "report": {"name_flag": ((34, 6), (34, 10)), "name_area": (range(34, 35), range(15, 36)),
                       "dept_flag": ((35, 6), (35, 10)), "dept_area": (range(35, 36), range(15, 36)),
                       "addr_area": (range(36, 37), range(6, 38))},
            "billing": {"name_flag": ((37, 6), (37, 10)), "name_area": (range(37, 38), range(15, 25)),
                        "dept_flag": ((38, 6), (38, 10)), "dept_area": (range(38, 39), range(15, 25)),
                        "addr_area": (range(39, 40), range(6, 38))},
        },
    },
    {
        "key": "OZ-156", "match": lambda g: g(0, 38) == "ＯＺ－１５６",
        "raise_name": (6, 5), "raise_addr": (7, 5), "raise_contact": (9, 5),
        "blocks": {
            "report": {"name_flag": ((35, 6), (35, 12)), "name_area": (range(35, 36), range(16, 45)),
                       "dept_flag": ((36, 6), (36, 12)), "dept_area": (range(36, 37), range(16, 45)),
                       "addr_area": (range(37, 38), range(6, 45))},
            "billing": {"name_flag": ((38, 6), (38, 12)), "name_area": (range(38, 39), range(16, 31)),
                        "dept_flag": ((39, 6), (39, 12)), "dept_area": (range(39, 40), range(16, 31)),
                        "addr_area": (range(40, 41), range(6, 45))},
        },
    },
]


def _oz_identify_template(get):
    for t in OZ_TEMPLATES:
        try:
            if t["match"](get):
                return t
        except Exception:
            continue
    return None


def _oz_scan_area(get, row_range, col_range):
    """罫線内の矩形範囲を読み取り順(上→下,左→右)に走査し、空でないセルを
    半角スペースで連結する(記入セルのずれ・複数セルへの分割に対応)。
    チェックボックス記号や、括弧のみのラベルセルは対象から除外する。"""
    skip = {_OZ_CHECK, _OZ_UNCHECK, "(", ")", "（", "）"}
    parts = []
    for r in row_range:
        for c in col_range:
            v = get(r, c)
            if v and v not in skip:
                parts.append(v)
    return " ".join(parts).strip()


def _oz_flag_state(get, pos_yes, pos_other):
    c1 = get(*pos_yes) == _OZ_CHECK
    c2 = get(*pos_other) == _OZ_CHECK
    if c1 and c2:
        return "both"
    if c1:
        return "depend"
    if c2:
        return "other"
    return "none"


def _oz_extract_block(get, tpl, block_key):
    """「宛名」行は使わず、「送付先」行のチェックのみで判定する。
    依頼先■ → 氏名:依頼先+担当者、住所:依頼先住所(上の行)
    その他■ → 氏名:送付先行の自由記入欄、住所:その下の住所欄"""
    b = tpl["blocks"][block_key]
    dept_state = _oz_flag_state(get, *b["dept_flag"])
    dept_free = _oz_scan_area(get, *b["dept_area"])
    addr_free = _oz_scan_area(get, *b["addr_area"])

    raise_name = get(*tpl["raise_name"])
    # 依頼先住所は「住所セル」と「その1行下のセル」を対象に半角スペースで連結する
    # (1行下がTEL行の場合はnormalize_textでTEL以降が除去され空になる)
    _ra_r, _ra_c = tpl["raise_addr"]
    raise_addr = " ".join(
        [s for s in (get(_ra_r, _ra_c), get(_ra_r + 1, _ra_c)) if s]
    )
    raise_contact = get(*tpl["raise_contact"])
    raise_full = "\n".join([s for s in (raise_name, raise_contact) if s])

    dept_txt = "送付先" if block_key == "report" else "請求送付先"
    errors = []

    if dept_state == "depend":
        name_value = raise_full or None
        addr_value = raise_addr or None
        if dept_free:
            errors.append(f"{dept_txt}: 「依頼先」選択だが自由記入欄に文字あり(不一致)")
        if not raise_addr:
            errors.append(f"{dept_txt}: 依頼先住所が空欄")
    elif dept_state == "other":
        name_value = dept_free or None
        addr_value = addr_free or None
        if not dept_free:
            errors.append(f"{dept_txt}: 「その他」選択だが自由記入欄が空欄")
        if not addr_free:
            errors.append(f"{dept_txt}: 住所欄が空欄")
    else:
        errors.append(f"{dept_txt}: 依頼先/その他が二重選択" if dept_state == "both"
                       else f"{dept_txt}: 依頼先/その他どちらも未選択")
        # どちらを見ればよいか判断できないため、実際に書かれている方を採用する
        if dept_free or addr_free:
            name_value = dept_free or None
            addr_value = addr_free or None
        else:
            name_value = raise_full or None
            addr_value = raise_addr or None

    addr_text = zenkaku_space_to_newline(addr_value) if addr_value else ""
    return {
        "氏名": name_value or "",
        "住所": addr_text,
        "_flag": tpl["key"],
        "_error": "; ".join(errors),
    }


def _oz_extract_requester(get, tpl):
    """「依頼先」そのもの(依頼先+担当者 / 依頼先住所)を抽出する。"""
    raise_name = get(*tpl["raise_name"])
    _ra_r, _ra_c = tpl["raise_addr"]
    raise_addr = " ".join(
        [s for s in (get(_ra_r, _ra_c), get(_ra_r + 1, _ra_c)) if s]
    )
    raise_contact = get(*tpl["raise_contact"])
    name_value = "\n".join([s for s in (raise_name, raise_contact) if s])
    errors = []
    if not raise_addr:
        errors.append("依頼先: 依頼先住所が空欄")
    return {
        "氏名": name_value,
        "住所": zenkaku_space_to_newline(raise_addr) if raise_addr else "",
        "_flag": tpl["key"],
        "_error": "; ".join(errors),
    }


def is_oz_workbook(path):
    """ブック内のいずれかのシートがOZ-15x様式に一致すればTrue"""
    try:
        for _name, get in _iter_sheet_cellfuncs(path):
            if _oz_identify_template(get) is not None:
                return True
    except Exception:
        return False
    return False


def extract_one_oz_file(path):
    """OZ-15x様式のブックから、記入されているシートをそれぞれ1件のデータとして
    抽出する(1ファイルに記入済みシートが3枚あれば3件×2ラベル=6データになる)。"""
    records = []
    matched_any = False
    base_name = os.path.basename(path)
    for sheet_name, get in _iter_sheet_cellfuncs(path):
        tpl = _oz_identify_template(get)
        if tpl is None:
            continue
        matched_any = True
        if not get(*tpl["raise_name"]):
            continue  # 未記入シートはスキップ
        label0 = _oz_extract_requester(get, tpl)
        label1 = _oz_extract_block(get, tpl, "report")
        label2 = _oz_extract_block(get, tpl, "billing")
        records.append({
            "_source_file": f"{base_name} [{sheet_name}]",
            "_path": path,
            "label0": label0,
            "label1": label1,
            "label2": label2,
        })

    if not records:
        msg = "記入済みのOZ-15xシートが見つかりませんでした" if matched_any else "OZ-15x様式として認識できませんでした"
        empty_label = {"氏名": "", "住所": "", "_flag": "", "_error": msg}
        records.append({
            "_source_file": base_name,
            "_path": path,
            "label0": dict(empty_label),
            "label1": dict(empty_label),
            "label2": dict(empty_label),
        })
    return records


def extract_by_rule(get_cell, flag_cell, cell_rules):
    flag = get_cell(flag_cell)
    result = {"氏名": "", "住所": "", "_flag": flag, "_error": ""}

    rule = cell_rules.get(flag)
    if rule is None:
        result["_error"] = f"{flag_cell}が「■」「□」のどちらでもありません(値:'{flag}')"
        return result

    name_lines = [get_cell(ref) for ref in rule["氏名セル"]]
    addr_lines = [zenkaku_space_to_newline(get_cell(ref)) for ref in rule["住所セル"]]
    result["氏名"] = "\n".join([s for s in name_lines if s])
    result["住所"] = "\n".join([s for s in addr_lines if s])

    if not result["氏名"] and not result["住所"]:
        result["_error"] = "宛名・住所ともに空でした"

    return result


def extract_requester_legacy(get_cell):
    """旧様式(A-ONE 72421様式)の「依頼先」: 氏名=G11・G14、住所=G12・G13"""
    rule = CELL_RULES_1["■"]
    name_lines = [get_cell(ref) for ref in rule["氏名セル"]]
    addr_lines = [zenkaku_space_to_newline(get_cell(ref)) for ref in rule["住所セル"]]
    result = {
        "氏名": "\n".join([s for s in name_lines if s]),
        "住所": "\n".join([s for s in addr_lines if s]),
        "_flag": "依頼先",
        "_error": "",
    }
    if not result["氏名"] and not result["住所"]:
        result["_error"] = "宛名・住所ともに空でした"
    return result


def _iter_sheet_getters(path):
    """旧様式用: (シート名, getter(ref))を全シート分返す。refは"G39"のような
    セル番地で、正規化済みの文字列を返す(空なら'')。"""
    for sheet_name, cellfunc in _iter_sheet_cellfuncs(path):
        def getter(ref, _f=cellfunc):
            row, col = coordinate_to_tuple(ref)
            return _f(row - 1, col - 1)
        yield sheet_name, getter


def extract_one_legacy_file(path):
    """旧様式(A-ONE 72421様式)のブックから、全シートを対象に、記入のある
    シートをそれぞれ1件のデータとして抽出する。
    依頼先の氏名・住所と、報告書・請求書の判定セル(G39・G42)がすべて空の
    シートは未記入とみなしてスキップする。記入済みシートが1枚も無い場合は
    エラー行を1件返す。"""
    records = []
    base_name = os.path.basename(path)
    for sheet_name, get_cell in _iter_sheet_getters(path):
        label0 = extract_requester_legacy(get_cell)
        label1 = extract_by_rule(get_cell, FLAG_CELL_1, CELL_RULES_1)
        label2 = extract_by_rule(get_cell, FLAG_CELL_2, CELL_RULES_2)
        if (not label0["氏名"] and not label0["住所"]
                and not label1["_flag"] and not label2["_flag"]):
            continue  # 完全に未記入のシートはスキップ
        records.append({
            "_source_file": f"{base_name} [{sheet_name}]",
            "_path": path,
            "label0": label0,
            "label1": label1,
            "label2": label2,
        })

    if not records:
        empty_label = {"氏名": "", "住所": "", "_flag": "",
                       "_error": "記入済みのシートが見つかりませんでした"}
        records.append({
            "_source_file": base_name,
            "_path": path,
            "label0": dict(empty_label),
            "label1": dict(empty_label),
            "label2": dict(empty_label),
        })
    return records


def extract_one_file(path):
    if is_oz_workbook(path):
        return extract_one_oz_file(path)
    return extract_one_legacy_file(path)


def record_slot_keys(rec, mode):
    """このレコードから、現在の「枠」設定で使う宛名のキー一覧を返す。
    手入力・コピーで作った行は、その行自身のキーだけを使う。"""
    only = rec.get("_only_key")
    if only:
        return [only]
    return list(SLOT_KEYS_BY_MODE.get(mode, SLOT_KEYS_BY_MODE[DEFAULT_SLOT_MODE]))


def iter_active_labels(records, mode):
    """(レコード, キー, ラベル) を印刷順に返す。削除済みの行は含まない。"""
    for rec in records:
        for key in record_slot_keys(rec, mode):
            label = rec.get(key)
            if label is None or label.get("_deleted"):
                continue
            yield rec, key, label


def apply_paragraph_alignment(paragraph, align, indent_pt, Pt, WD_ALIGN_PARAGRAPH):
    """段落に配置とインデントを設定する。
    左寄せ=左インデント / 右寄せ=右インデント / 中央=左右同じインデント"""
    try:
        indent = max(0.0, float(indent_pt))
    except (TypeError, ValueError):
        indent = 0.0
    pf = paragraph.paragraph_format
    if align == "right":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if indent > 0:
            pf.right_indent = Pt(indent)
    elif align == "center":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if indent > 0:
            pf.left_indent = Pt(indent)
            pf.right_indent = Pt(indent)
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if indent > 0:
            pf.left_indent = Pt(indent)


def compute_label_slots(records, per_page, skip_slots=None, slot_mode=DEFAULT_SLOT_MODE):
    """宛名シール: 印刷順に並べた枠のリストを返す(Word出力・PDF出力で共通)。
    各要素は (氏名, 住所)、または空欄にする枠なら None。"""
    skip_slots = skip_slots or set()

    data_slots = []
    for _rec, _key, label in iter_active_labels(records, slot_mode):
        if label.get("_error"):
            data_slots.append(None)
        else:
            data_slots.append((label["氏名"], label["住所"]))

    # 1枚目だけ、指定された枠(0始まりの通し番号)を空欄にして
    # その分だけデータの開始位置をずらす(既に使用済みのシールを飛ばして印刷するため)
    data_iter = iter(data_slots)
    slots = []
    for pos in range(per_page):
        if pos in skip_slots:
            slots.append(None)
        else:
            try:
                slots.append(next(data_iter))
            except StopIteration:
                break
    slots.extend(data_iter)
    return slots


def build_label_document(records, out_path, settings, skip_slots=None, slot_mode=DEFAULT_SLOT_MODE):
    try:
        from docx import Document
        from docx.shared import Cm, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL
        from docx.enum.section import WD_ORIENT
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        raise ImportError(
            "Wordファイルを作るには python-docx が必要です。"
            "コマンドで `pip install python-docx` を実行してから、もう一度試してください。"
        )

    cols = settings["label_cols"]
    rows = settings["label_rows"]
    width_mm = settings["label_width_mm"]
    height_mm = settings["label_height_mm"]
    margin_top = settings["margin_top_mm"]
    safety = settings["print_safety_mm"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]

    margin_left_right = (PAGE_WIDTH_MM - width_mm * cols) / 2
    margin_bottom = PAGE_HEIGHT_MM - margin_top - height_mm * rows - safety

    def set_font(run):
        run.font.size = Pt(font_size)
        run.font.name = font_name
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.append(rFonts)
        rFonts.set(qn('w:eastAsia'), font_name)

    per_page = cols * rows
    slots = compute_label_slots(records, per_page, skip_slots, slot_mode)

    doc = Document()

    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Cm(PAGE_WIDTH_MM / 10)
    section.page_height = Cm(PAGE_HEIGHT_MM / 10)
    section.top_margin = Cm(margin_top / 10)
    section.bottom_margin = Cm(margin_bottom / 10)
    section.left_margin = Cm(margin_left_right / 10)
    section.right_margin = Cm(margin_left_right / 10)

    def set_cell_width(cell, cm_value):
        cell.width = Cm(cm_value)
        tcPr = cell._tc.get_or_add_tcPr()
        tcW = tcPr.find(qn('w:tcW'))
        if tcW is None:
            tcW = tcPr.makeelement(qn('w:tcW'), {})
            tcPr.append(tcW)
        tcW.set(qn('w:w'), str(int(cm_value * 567)))
        tcW.set(qn('w:type'), 'dxa')

    num_pages = (len(slots) + per_page - 1) // per_page if slots else 0

    for page in range(num_pages):
        table = doc.add_table(rows=rows, cols=cols)
        table.autofit = False

        for r in range(rows):
            row = table.rows[r]
            row.height = Cm(height_mm / 10)
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST

            for c in range(cols):
                idx = page * per_page + r * cols + c
                cell = row.cells[c]
                set_cell_width(cell, width_mm / 10)

                cell.text = ""
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                p_addr = cell.paragraphs[0]
                apply_paragraph_alignment(
                    p_addr, settings.get("addr_align", "left"),
                    settings.get("addr_indent_pt", 21.0), Pt, WD_ALIGN_PARAGRAPH)
                p_name = cell.add_paragraph()
                apply_paragraph_alignment(
                    p_name, settings.get("name_align", "center"),
                    settings.get("name_indent_pt", 0.0), Pt, WD_ALIGN_PARAGRAPH)

                if idx < len(slots) and slots[idx] is not None:
                    name, addr = slots[idx]
                    run_addr = p_addr.add_run(addr)
                    set_font(run_addr)
                    run_name = p_name.add_run(name)
                    set_font(run_name)

                    total_lines = (addr.count("\n") + 1) + (name.count("\n") + 1)
                    line_height_pt = font_size * 1.2
                    content_height_pt = total_lines * line_height_pt
                    row_height_pt = height_mm * 2.83465
                    space_before_pt = max(0, (row_height_pt - content_height_pt) / 2)
                    p_addr.paragraph_format.space_before = Pt(space_before_pt)

    doc.save(out_path)


def envelope_geometry(settings):
    """封筒モードの寸法の計算(Word出力・PDF出力で共通)。
    封筒サイズ、印刷可能な幅、住所氏名の印字枠の幅・高さ、上辺から印字枠までの長さなどを返す。"""
    page_w = settings["envelope_width_mm"]
    page_h = settings["envelope_height_mm"]
    margin_left_mm = settings.get("envelope_margin_left_mm", 8.0)
    margin_right_mm = settings.get("envelope_margin_right_mm", 5.0)
    font_name = settings["envelope_font_name"]
    font_size = settings["envelope_font_size_pt"]

    # 実際に印字できる幅(左右マージンを引いた内側の領域)。
    usable_width_mm = max(10.0, page_w - margin_left_mm - margin_right_mm)

    # 住所氏名の印字枠の幅・高さ(設定で編集可能。既定値はプリセットごとの目安)
    content_width_mm = min(usable_width_mm, settings.get("envelope_content_width_mm", usable_width_mm / 2))
    content_width_mm = max(10.0, content_width_mm)

    # 住所・氏名を印字できる高さ
    # (プリンターの印刷可能範囲(用紙端付近は印字不可)を考慮し、下端の
    # 安全マージンを8mm確保して別ページに溢れるのを防ぐ)
    BOTTOM_SAFETY_MM = 8.0
    remaining_mm = max(10.0, page_h - BOTTOM_SAFETY_MM)

    content_height_mm = min(remaining_mm, settings.get("envelope_content_height_mm", remaining_mm * 0.45))
    content_height_mm = max(10.0, content_height_mm)

    # 封筒の上辺から印字枠までの長さ(未設定の古い設定は従来の自動配分と同じ位置)
    top_offset_mm = settings.get("envelope_content_top_mm")
    if top_offset_mm is None:
        top_offset_mm = legacy_envelope_top_mm(settings)
    # 印字枠が用紙(下端の安全マージンを除く)からはみ出さないように収める
    top_offset_mm = max(0.0, min(float(top_offset_mm), remaining_mm - content_height_mm))

    return {
        "page_w": page_w,
        "page_h": page_h,
        "margin_left_mm": margin_left_mm,
        "margin_right_mm": margin_right_mm,
        "font_name": font_name,
        "font_size": font_size,
        "usable_width_mm": usable_width_mm,
        "content_width_mm": content_width_mm,
        "content_height_mm": content_height_mm,
        "top_offset_mm": top_offset_mm,
        "line_height_pt": font_size * ENVELOPE_LINE_HEIGHT_RATIO,
    }


def build_envelope_document(records, out_path, settings, slot_mode=DEFAULT_SLOT_MODE):
    """封筒モード: データ1件につき用紙(封筒サイズ)1枚を出力し、
    封筒の中央に配置した印字枠(幅・高さは設定で編集可能)の中に、
    郵便番号を含む住所(左寄せ)・氏名(中央寄せ)を横書きで印字する。"""
    try:
        from docx import Document
        from docx.shared import Cm, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
        from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL
        from docx.enum.section import WD_ORIENT
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except ImportError:
        raise ImportError(
            "Wordファイルを作るには python-docx が必要です。"
            "コマンドで `pip install python-docx` を実行してから、もう一度試してください。"
        )

    geo = envelope_geometry(settings)
    page_w = geo["page_w"]
    page_h = geo["page_h"]
    margin_left_mm = geo["margin_left_mm"]
    margin_right_mm = geo["margin_right_mm"]
    font_name = geo["font_name"]
    font_size = geo["font_size"]
    usable_width_mm = geo["usable_width_mm"]
    content_width_mm = geo["content_width_mm"]
    content_height_mm = geo["content_height_mm"]
    top_offset_mm = geo["top_offset_mm"]
    line_height_pt = geo["line_height_pt"]

    def set_font(run, size_pt):
        run.font.size = Pt(size_pt)
        run.font.name = font_name
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = rPr.makeelement(qn('w:rFonts'), {})
            rPr.append(rFonts)
        rFonts.set(qn('w:eastAsia'), font_name)

    def zero_cell_margins(table):
        """セルの既定の上下余白をゼロにし、行の高さ合計が封筒サイズをはみ出して
        ページが分かれてしまう問題を防ぐ。"""
        tblPr = table._tbl.tblPr
        tblCellMar = OxmlElement('w:tblCellMar')
        for side in ('top', 'left', 'bottom', 'right'):
            node = OxmlElement(f'w:{side}')
            node.set(qn('w:w'), '20' if side in ('left', 'right') else '0')
            node.set(qn('w:type'), 'dxa')
            tblCellMar.append(node)
        tblPr.append(tblCellMar)

    # 1件(label1/label2)ごとに1枚の封筒として扱う
    entries = []
    for rec, _key, label in iter_active_labels(records, slot_mode):
        if not label.get("_error"):
            entries.append((rec["_source_file"], label["氏名"], label["住所"]))

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(page_w / 10)
    section.page_height = Cm(page_h / 10)
    section.orientation = WD_ORIENT.PORTRAIT if page_h >= page_w else WD_ORIENT.LANDSCAPE
    section.top_margin = Cm(0)
    section.bottom_margin = Cm(0)
    section.left_margin = Cm(margin_left_mm / 10)
    section.right_margin = Cm(margin_right_mm / 10)

    printed = 0
    no_postal = []

    for i, (source_file, name, addr) in enumerate(entries):
        if i > 0:
            pbreak_p = doc.add_paragraph()
            pbreak_p.add_run().add_break(WD_BREAK.PAGE)

        postal, addr_display = split_postal_and_address(addr)
        if postal:
            digits = postal[0] + postal[1]
            printed += 1
            # 郵便番号を住所の前に追加（「〒123-4567」の形式）
            addr_with_postal = f"〒{postal[0]}-{postal[1]}\n{addr_display}"
        else:
            digits = None
            addr_with_postal = addr
            no_postal.append(f"{source_file}({name or '氏名不明'})")

        # 表を使用して配置を制御（3列：左空白・中央住所氏名・右空白）
        # 印字枠を封筒幅の中央に配置(幅は設定値、左右は残りを均等配分)
        table = doc.add_table(rows=2, cols=3)
        table.autofit = False
        zero_cell_margins(table)

        side_width_mm = max(0.0, (usable_width_mm - content_width_mm) / 2)
        side_width_cm = side_width_mm / 10       # 左右の空白
        content_width_cm = content_width_mm / 10  # 中央の印字枠

        for row in table.rows:
            row.cells[0].width = Cm(side_width_cm)
            row.cells[1].width = Cm(content_width_cm)
            row.cells[2].width = Cm(side_width_cm)

        # 1行目：封筒の上辺から印字枠までの余白(固定の高さ)
        row_top = table.rows[0]
        row_top.height = Cm(max(top_offset_mm, 0.1) / 10)
        row_top.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for c in row_top.cells:
            c.text = ""

        # 2行目：印字枠。郵便番号+住所 → 氏名 を、文字サイズに合わせた行の高さで
        # 上から詰めて並べる(枠の高さの中で均等に割り振ることはしない)
        row_body = table.rows[1]
        row_body.height = Cm(content_height_mm / 10)
        row_body.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        row_body.cells[0].text = ""
        row_body.cells[2].text = ""
        cell_body = row_body.cells[1]
        cell_body.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        cell_body.text = ""

        p_addr = cell_body.paragraphs[0]
        apply_paragraph_alignment(
            p_addr, settings.get("addr_align", "left"),
            settings.get("addr_indent_pt", 21.0), Pt, WD_ALIGN_PARAGRAPH)
        p_addr.paragraph_format.space_before = Pt(0)
        p_addr.paragraph_format.space_after = Pt(0)
        p_addr.paragraph_format.line_spacing = Pt(line_height_pt)
        set_font(p_addr.add_run(addr_with_postal), font_size)

        p_name = cell_body.add_paragraph()
        apply_paragraph_alignment(
            p_name, settings.get("name_align", "center"),
            settings.get("name_indent_pt", 0.0), Pt, WD_ALIGN_PARAGRAPH)
        p_name.paragraph_format.space_before = Pt(0)
        p_name.paragraph_format.space_after = Pt(0)
        p_name.paragraph_format.line_spacing = Pt(line_height_pt)
        set_font(p_name.add_run(name), font_size)

    doc.save(out_path)
    return {"total": len(entries), "printed": printed, "no_postal": no_postal}


# ==================================================================
# PDF出力(reportlabで直接描画する)
# ------------------------------------------------------------------
# Word等のOffice製品が入っていないPCでも、PDFビューア(Edge・Adobe Reader等)
# があれば表示・印刷できる。Word出力と同じ設定値(面数・1片のサイズ・余白・
# 印字枠・フォント・配置・インデント)から、同じ位置に文字を描く。
# ※PDFを印刷するときは、必ず「拡大/縮小なし(実際のサイズ)」で印刷すること。
# ==================================================================
# ---- Word出力(python-docxの既定の文書)の動きに合わせるための値 ----
PDF_LABEL_CELL_PAD_MM = 1.9       # 宛名シールの1片の左右の内側余白(Wordの表の既定値)
PDF_ENVELOPE_CELL_PAD_MM = 0.35   # 封筒の印字枠の左右の内側余白(Word出力の表と同じ)
PDF_LABEL_LINE_MULT = 1.15        # 宛名シールの行間(文書の既定=1.15倍。フォントの「1行」の高さに掛ける)
PDF_LABEL_PARA_AFTER_PT = 10.0    # 宛名シールの段落の後ろの空き(文書の既定=10pt)
PDF_LABEL_EST_LINE_RATIO = 1.2    # Word出力が「上の空き」を計算するときの行の高さの見積もり(1.2倍)
PDF_EXACT_BASELINE_RATIO = 0.8    # 行の高さを固定した行(封筒)で、行の上端からベースラインまでの割合

# Windowsに標準で入っている日本語フォント名 → (ファイル名, TTCファイル内の何番目か) の候補
_WINDOWS_FONT_FILES = {
    "游ゴシック": [("YuGothR.ttc", 0), ("YuGothM.ttc", 0)],
    "游明朝": [("yumin.ttf", 0)],
    "メイリオ": [("meiryo.ttc", 0)],
    "MS ゴシック": [("msgothic.ttc", 0)],
    "MS Pゴシック": [("msgothic.ttc", 2)],
    "MS 明朝": [("msmincho.ttc", 0)],
    "MS P明朝": [("msmincho.ttc", 1)],
    "BIZ UDゴシック": [("BIZ-UDGothicR.ttc", 0)],
    "BIZ UDPゴシック": [("BIZ-UDGothicR.ttc", 1)],
    "BIZ UD明朝": [("BIZ-UDMinchoM.ttc", 0)],
    "BIZ UDP明朝": [("BIZ-UDMinchoM.ttc", 1)],
    "HG丸ｺﾞｼｯｸM-PRO": [("HGRSMP.TTF", 0)],
    "UD デジタル 教科書体 N-R": [("UDDigiKyokashoN-R.ttc", 0)],
}

_PDF_FONT_CACHE = {}
_PDF_FONT_METRICS = {}  # reportlab上のフォント名 → (ascent, descent, 1行の高さ)  すべて文字サイズに対する倍率


def _read_font_metrics(path, idx):
    """TrueType/TTCファイルから (ascent, descent, 1行の高さ) を、文字サイズに対する倍率で返す。
    1行の高さは、Wordが「1行」の行間にする高さ(winAscent+winDescent+外部レディング)。
    游ゴシック・メイリオなど、行間が広いフォントでもWordに近い行の位置になる。
    読み取れなければ None。"""
    import struct
    try:
        with open(path, "rb") as f:
            head = f.read(12)
            base = 0
            if head[:4] == b"ttcf":  # TTC(複数フォントの集まり)
                num = struct.unpack(">I", head[8:12])[0]
                if idx >= num:
                    return None
                f.seek(12 + 4 * idx)
                base = struct.unpack(">I", f.read(4))[0]
                f.seek(base)
                head = f.read(12)
            num_tables = struct.unpack(">H", head[4:6])[0]
            tables = {}
            f.seek(base + 12)
            for _ in range(num_tables):
                rec = f.read(16)
                off, _ln = struct.unpack(">II", rec[8:16])
                tables[rec[:4]] = off

            def read_table(tag, n):
                f.seek(tables[tag])
                return f.read(n)

            upem = struct.unpack(">H", read_table(b"head", 20)[18:20])[0]
            h_asc, h_desc, h_gap = struct.unpack(">hhh", read_table(b"hhea", 10)[4:10])
            if b"OS/2" in tables:
                win_a, win_d = struct.unpack(">HH", read_table(b"OS/2", 78)[74:78])
            else:
                win_a, win_d = h_asc, -h_desc
            if upem <= 0 or win_a + win_d <= 0:
                return None
            leading = max(0, h_gap - ((win_a + win_d) - (h_asc - h_desc)))
            return win_a / upem, win_d / upem, (win_a + win_d + leading) / upem
    except Exception:
        return None


def pdf_font_metrics(font):
    """register_pdf_font() が返したフォント名の (ascent, descent, 1行の高さ) を返す(文字サイズに対する倍率)。"""
    m = _PDF_FONT_METRICS.get(font)
    if m:
        return m
    from reportlab.pdfbase import pdfmetrics
    asc, desc = pdfmetrics.getAscentDescent(font, 1000)
    m = (asc / 1000.0, -desc / 1000.0, (asc - desc) / 1000.0)
    _PDF_FONT_METRICS[font] = m
    return m


def _font_search_dirs():
    """フォントファイルを探すフォルダ。Windows標準、ユーザーが後から入れた分、
    アプリと同じ場所の fonts フォルダ(任意)の順。"""
    dirs = []
    windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot")
    if windir:
        dirs.append(os.path.join(windir, "Fonts"))
    local = os.environ.get("LOCALAPPDATA")
    if local:
        dirs.append(os.path.join(local, "Microsoft", "Windows", "Fonts"))
    dirs.append(os.path.join(BASE_DIR, "fonts"))
    extra = os.environ.get("ATENA_PRINT_FONT_DIR")  # 動作確認用(Windows以外でも探せるようにする)
    if extra:
        dirs.append(extra)
    return dirs


def _registry_fonts():
    """Windowsにインストール済みのフォントの (表示名, ファイルパス) 一覧(レジストリから取得)。
    Windows以外、または読み取れない場合は空のリスト。"""
    result = []
    try:
        import winreg
    except ImportError:
        return result
    windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot") or r"C:\Windows"
    sources = [
        (winreg.HKEY_LOCAL_MACHINE, os.path.join(windir, "Fonts")),
        (winreg.HKEY_CURRENT_USER,
         os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")),
    ]
    for hive, base in sources:
        try:
            with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                i = 0
                while True:
                    try:
                        disp, val, _t = winreg.EnumValue(key, i)
                    except OSError:
                        break
                    i += 1
                    if isinstance(val, str):
                        result.append((disp, val if os.path.isabs(val) else os.path.join(base, val)))
        except OSError:
            continue
    return result


def _find_font_file(font_name):
    """フォント名から (ファイルのパス, TTCファイル内の番号) を探す。見つからなければ None。
    ① Windows標準の日本語フォント名の対応表 → ② レジストリの表示名(英語名や、
    後から入れたフォント) → ③ フォルダ内の「フォント名.ttf/.ttc」の順に探す。"""
    dirs = _font_search_dirs()
    for fname, idx in _WINDOWS_FONT_FILES.get(font_name, []):
        for d in dirs:
            p = os.path.join(d, fname)
            if os.path.isfile(p):
                return p, idx

    key = font_name.strip().lower()
    best = None  # (優先度, パス, 番号) 小さいほど優先
    for disp, path in _registry_fonts():
        if os.path.splitext(path)[1].lower() not in (".ttf", ".ttc") or not os.path.isfile(path):
            continue
        names = [n.strip() for n in re.sub(r"\s*\((TrueType|OpenType)\)\s*$", "", disp).split(" & ")]
        for i, n in enumerate(names):
            nl = n.lower()
            if nl == key:
                prio = 0
            elif nl == key + " regular":
                prio = 1
            elif nl.startswith(key + " "):
                prio = 2
            else:
                continue
            if best is None or prio < best[0]:
                best = (prio, path, i)
    if best:
        return best[1], best[2]

    norm = re.sub(r"[\s_\-]", "", key)
    for d in dirs:
        try:
            names = os.listdir(d)
        except OSError:
            continue
        for fn in names:
            stem, ext = os.path.splitext(fn)
            if ext.lower() in (".ttf", ".ttc") and re.sub(r"[\s_\-]", "", stem.lower()) == norm:
                return os.path.join(d, fn), 0
    return None


def register_pdf_font(font_name):
    """PDF用に日本語フォントをreportlabへ登録し、(reportlab上のフォント名, 代替フォントか) を返す。
    ・見つかったフォントはPDFに埋め込む(PDFを開くPCにそのフォントが無くても同じ見た目になる)。
    ・見つからない/読み込めない場合だけ、PDFビューア側の日本語フォントで表示する
      代替フォント(ゴシック体、フォント名に「明朝」を含むときは明朝体)にする。"""
    cached = _PDF_FONT_CACHE.get(font_name)
    if cached:
        return cached
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont

    result = None
    found = _find_font_file(font_name)
    if found:
        path, idx = found
        rl_name = f"AtenaPDF{len(_PDF_FONT_CACHE)}"
        try:
            pdfmetrics.registerFont(TTFont(rl_name, path, subfontIndex=idx))
            result = (rl_name, False)
            metrics = _read_font_metrics(path, idx)
            if metrics:
                _PDF_FONT_METRICS[rl_name] = metrics
        except Exception:
            result = None
    if result is None:
        is_serif = "明朝" in font_name or "mincho" in font_name.lower()
        face = "HeiseiMin-W3" if is_serif else "HeiseiKakuGo-W5"
        pdfmetrics.registerFont(UnicodeCIDFont(face))
        result = (face, True)
    _PDF_FONT_CACHE[font_name] = result
    return result


_PDF_NO_LINE_START = set("、。，．・：；？！）〕］｝〉》」』】ゝゞヽヾーァィゥェォッャュョヮヵヶぁぃぅぇぉっゃゅょゎ々!),.:;?]}")
_PDF_NO_LINE_END = set("（〔［｛〈《「『【([{")


def _pdf_wrap(text, font, size, max_w):
    """文字数に応じて折り返し、行のリストを返す。\\n は改行。
    行頭に来てはいけない文字(句読点・閉じ括弧など)と、行末に来てはいけない文字
    (開き括弧など)、英数字の途中での折り返しは、できるだけ避ける。"""
    from reportlab.pdfbase.pdfmetrics import stringWidth

    def is_word(ch):
        return ch.isascii() and ch.isalnum()

    lines = []
    for para in text.split("\n"):
        cur = ""
        for ch in para:
            if cur and stringWidth(cur + ch, font, size) > max_w:
                if ch in _PDF_NO_LINE_START:
                    cur += ch  # 句読点などは行末にぶら下げる
                    continue
                if cur[-1] in _PDF_NO_LINE_END and len(cur) > 1:
                    lines.append(cur[:-1])
                    cur = cur[-1] + ch
                    continue
                if is_word(ch) and is_word(cur[-1]):
                    j = len(cur)
                    while j > 0 and is_word(cur[j - 1]):
                        j -= 1
                    if j > 0:  # 英数字のかたまりごと次の行へ送る
                        lines.append(cur[:j])
                        cur = cur[j:] + ch
                        continue
                lines.append(cur)
                cur = ch
            else:
                cur += ch
        lines.append(cur)
    return lines


def _pdf_layout_paragraph(text, font, size, align, indent_pt, width_pt):
    """段落を折り返し、[(行の文字列, 左端からの位置pt), ...] を返す。
    インデントの意味はWord出力と同じ(左寄せ=左から、右寄せ=右から、
    中央=左右それぞれから空ける)。"""
    from reportlab.pdfbase.pdfmetrics import stringWidth
    try:
        indent = max(0.0, float(indent_pt))
    except (TypeError, ValueError):
        indent = 0.0
    if align == "center":
        avail = width_pt - indent * 2
    else:
        avail = width_pt - indent
    avail = max(avail, size)  # 極端に狭くても1文字は置けるようにする
    out = []
    for line in _pdf_wrap(text, font, size, avail):
        w = stringWidth(line, font, size)
        if align == "right":
            x = width_pt - indent - w
        elif align == "center":
            x = indent + (avail - w) / 2
        else:
            x = indent
        out.append((line, x))
    return out


def _pdf_draw_lines(c, page_h_pt, font, size, lines, x_origin, y_top, pitch, baseline_off):
    """lines の各行を、y_top(ページ上端からの位置pt)から行の間隔 pitch ごとに下へ描く。
    baseline_off は「行の上端からベースラインまでの距離」。最後の行の下端の位置を返す。"""
    c.setFont(font, size)
    y = y_top
    for text, dx in lines:
        if text:
            c.drawString(x_origin + dx, page_h_pt - (y + baseline_off), text)
        y += pitch
    return y


def _require_reportlab():
    try:
        from reportlab.pdfgen import canvas
        from reportlab.lib.units import mm
    except ImportError:
        raise ImportError(
            "PDFを作るには reportlab が必要です。"
            "コマンドで `pip install reportlab` を実行してから、もう一度試してください。"
        )
    return canvas, mm


def build_label_pdf(records, out_path, settings, skip_slots=None, slot_mode=DEFAULT_SLOT_MODE):
    """宛名シールをPDFで出力する(Word出力と同じ設定値・同じ枠の並び)。
    Word出力(build_label_document)の位置の決まり方を、そのまま計算で再現する:
      ・表は(互換モードの都合で)左へセルの内側余白ぶん食い込むので、文字の左端は
        「左右余白+列の幅×列番号」の位置から始まる(折り返しの幅は 1片の幅-内側余白×2)
      ・住所の段落の前に「(1片の高さ-文字の見積もり高さ)÷2」の空きを入れ、
        段落の後ろには10ptの空き、行間はフォントの「1行」の高さの1.15倍
      ・上の空き+住所+氏名を合わせたかたまりを、1片の中で縦中央に置く
    戻り値: {"font_fallback": 代替フォントを使ったときの元のフォント名(使わなければ None)}"""
    canvas, mm = _require_reportlab()

    cols = settings["label_cols"]
    rows = settings["label_rows"]
    width_mm = settings["label_width_mm"]
    height_mm = settings["label_height_mm"]
    margin_top = settings["margin_top_mm"]
    font_name = settings["font_name"]
    font_size = settings["font_size_pt"]

    font, fallback = register_pdf_font(font_name)
    asc_em, desc_em, natural_em = pdf_font_metrics(font)
    pitch = PDF_LABEL_LINE_MULT * natural_em * font_size
    # 行の上端からベースラインまで(行間の余り・外部レディングは、行の上側に入る)
    baseline_off = pitch - desc_em * font_size
    after = PDF_LABEL_PARA_AFTER_PT

    margin_lr = (PAGE_WIDTH_MM - width_mm * cols) / 2
    per_page = cols * rows
    slots = compute_label_slots(records, per_page, skip_slots, slot_mode)
    num_pages = (len(slots) + per_page - 1) // per_page if slots else 0

    page_h_pt = PAGE_HEIGHT_MM * mm
    inner_w = width_mm * mm - PDF_LABEL_CELL_PAD_MM * mm * 2
    cell_h = height_mm * mm

    c = canvas.Canvas(out_path, pagesize=(PAGE_WIDTH_MM * mm, page_h_pt))
    c.setTitle(DEFAULT_OUTPUT_BASENAME)
    for page in range(max(num_pages, 1)):
        for r in range(rows):
            for col in range(cols):
                idx = page * per_page + r * cols + col
                if idx >= len(slots) or slots[idx] is None:
                    continue
                name, addr = slots[idx]
                addr_lines = _pdf_layout_paragraph(
                    addr, font, font_size, settings.get("addr_align", "left"),
                    settings.get("addr_indent_pt", 21.0), inner_w)
                name_lines = _pdf_layout_paragraph(
                    name, font, font_size, settings.get("name_align", "center"),
                    settings.get("name_indent_pt", 0.0), inner_w)

                # 住所の段落の前の空き(Word出力と同じ見積もり。折り返しではなく改行の数で数える)
                est_lines = (addr.count("\n") + 1) + (name.count("\n") + 1)
                space_before = max(0.0, (cell_h - est_lines * font_size * PDF_LABEL_EST_LINE_RATIO) / 2)
                total = (space_before + (len(addr_lines) + len(name_lines)) * pitch + after * 2)
                top_gap = max(0.0, (cell_h - total) / 2)

                x0 = (margin_lr + col * width_mm) * mm
                y0 = (margin_top + r * height_mm) * mm
                y = y0 + top_gap + space_before
                y = _pdf_draw_lines(c, page_h_pt, font, font_size, addr_lines, x0, y, pitch, baseline_off)
                _pdf_draw_lines(c, page_h_pt, font, font_size, name_lines, x0, y + after, pitch, baseline_off)
        c.showPage()
    c.save()
    return {"font_fallback": font_name if fallback else None}


def build_envelope_pdf(records, out_path, settings, slot_mode=DEFAULT_SLOT_MODE):
    """封筒をPDFで出力する(データ1件につき封筒サイズの1ページ)。
    寸法はWord出力と同じ envelope_geometry() で計算し、印字枠の上端から
    文字サイズに合わせた行の高さで、住所(郵便番号つき)→氏名の順に上から詰めて描く。
    戻り値: {"total", "printed", "no_postal", "font_fallback"}"""
    canvas, mm = _require_reportlab()

    geo = envelope_geometry(settings)
    page_w, page_h = geo["page_w"], geo["page_h"]
    font_size = geo["font_size"]
    line_h = geo["line_height_pt"]

    font, fallback = register_pdf_font(geo["font_name"])

    entries = []
    for rec, _key, label in iter_active_labels(records, slot_mode):
        if not label.get("_error"):
            entries.append((rec["_source_file"], label["氏名"], label["住所"]))

    # 文字の左端は、Word出力と同じく左マージン+左の空白(表が左へ内側余白ぶん食い込むので、
    # 内側余白は加えない)。折り返しの幅は 印字枠の幅-内側余白×2。
    side_w = max(0.0, (geo["usable_width_mm"] - geo["content_width_mm"]) / 2)
    box_x = (geo["margin_left_mm"] + side_w) * mm
    box_w = (geo["content_width_mm"] - PDF_ENVELOPE_CELL_PAD_MM * 2) * mm
    y_top = max(geo["top_offset_mm"], 0.1) * mm
    page_h_pt = page_h * mm
    baseline_off = line_h * PDF_EXACT_BASELINE_RATIO

    c = canvas.Canvas(out_path, pagesize=(page_w * mm, page_h_pt))
    c.setTitle(DEFAULT_OUTPUT_BASENAME)
    printed = 0
    no_postal = []
    for source_file, name, addr in entries:
        postal, addr_display = split_postal_and_address(addr)
        if postal:
            printed += 1
            addr_with_postal = f"〒{postal[0]}-{postal[1]}\n{addr_display}"
        else:
            addr_with_postal = addr
            no_postal.append(f"{source_file}({name or '氏名不明'})")

        lines = _pdf_layout_paragraph(
            addr_with_postal, font, font_size, settings.get("addr_align", "left"),
            settings.get("addr_indent_pt", 21.0), box_w)
        lines += _pdf_layout_paragraph(
            name, font, font_size, settings.get("name_align", "center"),
            settings.get("name_indent_pt", 0.0), box_w)
        _pdf_draw_lines(c, page_h_pt, font, font_size, lines, box_x, y_top, line_h, baseline_off)
        c.showPage()
    if not entries:
        c.showPage()
    c.save()
    return {"total": len(entries), "printed": printed, "no_postal": no_postal,
            "font_fallback": geo["font_name"] if fallback else None}


def find_input_files_in_dir(in_dir):
    files = []
    for ext in SUPPORTED_EXTS:
        files.extend(glob.glob(os.path.join(in_dir, f"*{ext}")))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    return sorted(set(files))


def get_unique_output_path(path):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    n = 2
    while True:
        candidate = f"{base}({n}){ext}"
        if not os.path.exists(candidate):
            return candidate
        n += 1


# ==================================================================
# 画面の配色(UI案1「デジタル庁ブルー」)
# ==================================================================
# 画面の色はすべてここで決める。印刷結果と、紙を表す白い図(プレビュー・説明図・
# 枠の指定)の色は、テーマに含めない。
THEMES = {
    "mist": dict(
        UI_BLUE="#3460FB",        # 主役の色(宛名印刷ボタン・タイトルバー)
        UI_BLUE_DARK="#2B50D6",   # 主役の縁・ホバー
        UI_BLUE_PRESS="#2342B8",  # 主役の押下
        UI_BLUE_TEXT="#2F57E0",   # 地の上の、色つきの線と文字
        UI_ON_BLUE="#FFFFFF",     # 主役の上の文字
        UI_BLUE_PALE="#E8F1FE",   # 選択行・ボタンのホバー
        UI_PALE_PRESS="#D6E4FD",
        UI_WHITE="#FFFFFF",       # 入力欄・一覧の面
        UI_PAGE="#F1F5FF",        # ウィンドウの地
        UI_TINT="#E3EAF8",        # 見出し・ログ・ドロップ枠の面
        UI_MIST_DARK="#CFDCFF",   # ボタンの左上の濃い部分(右下で地の色に一致する)
        UI_MIST_HOVER="#C2D3FF",
        UI_MIST_PRESS="#B3C7FF",
        UI_MIST_SHINE="#FFFFFF",  # ボタンの上辺と左辺の反射線
        UI_TEXT="#1A1A1A",
        UI_INK="#333333",         # ドロップ枠とログの文字
        UI_SUB="#4D4D4D",
        UI_NOTE="#777777",        # 注記
        UI_LINE="#8D8D8D",
        UI_LINE_LIGHT="#CCCCCC",
        UI_DISABLED_TEXT="#8D8D8D",
        UI_DISABLED_BG="#CCCCCC",
        UI_DISABLED_ON="#7A7A7A",
        UI_HEADING_ACTIVE="#E6E6E6",
        UI_SCROLL="#C9D3EA",
        UI_SCROLL_ACTIVE="#BFBFBF",
        UI_ERROR_BG="#FDEEEE",
        UI_ERROR_TEXT="#B30000",
        UI_STATUS_BG="#FFF3E0",   # 状態を表示する小窓
        UI_EDIT_BG="#FFFDE7",     # 一覧を直接直す小窓
        UI_POPUP_LINE="#C9C9C9",
    ),
    "midnight": dict(
        UI_BLUE="#7C98FF",
        UI_BLUE_DARK="#6A86F0",
        UI_BLUE_PRESS="#5874DC",
        UI_BLUE_TEXT="#9DB2FF",
        UI_ON_BLUE="#10131C",
        UI_BLUE_PALE="#2E3F6B",
        UI_PALE_PRESS="#384C80",
        UI_WHITE="#1C2433",
        UI_PAGE="#141A26",
        UI_TINT="#26314A",
        UI_MIST_DARK="#2B3A5E",
        UI_MIST_HOVER="#354874",
        UI_MIST_PRESS="#405689",
        UI_MIST_SHINE="#46557F",
        UI_TEXT="#E8EDF7",
        UI_INK="#DCE3F2",
        UI_SUB="#B4BED2",
        UI_NOTE="#97A2B8",
        UI_LINE="#56627C",
        UI_LINE_LIGHT="#39445C",
        UI_DISABLED_TEXT="#6C768C",
        UI_DISABLED_BG="#333C50",
        UI_DISABLED_ON="#8A93A8",
        UI_HEADING_ACTIVE="#303C58",
        UI_SCROLL="#3A4766",
        UI_SCROLL_ACTIVE="#4B5A80",
        UI_ERROR_BG="#4A2329",
        UI_ERROR_TEXT="#FFA8A8",
        UI_STATUS_BG="#4A3A24",
        UI_EDIT_BG="#3D3A22",
        UI_POPUP_LINE="#5A6478",
    ),
    "graphite": dict(
        UI_BLUE="#E0A84E",
        UI_BLUE_DARK="#CB963F",
        UI_BLUE_PRESS="#B48434",
        UI_BLUE_TEXT="#EDBE70",
        UI_ON_BLUE="#1B1B1D",
        UI_BLUE_PALE="#4A3F2A",
        UI_PALE_PRESS="#574A31",
        UI_WHITE="#242427",
        UI_PAGE="#1B1B1D",
        UI_TINT="#303034",
        UI_MIST_DARK="#3D3527",
        UI_MIST_HOVER="#4A402E",
        UI_MIST_PRESS="#574A35",
        UI_MIST_SHINE="#55555C",
        UI_TEXT="#ECECEC",
        UI_INK="#E0E0E0",
        UI_SUB="#BDBDBD",
        UI_NOTE="#A0A0A0",
        UI_LINE="#66666B",
        UI_LINE_LIGHT="#44444A",
        UI_DISABLED_TEXT="#77777C",
        UI_DISABLED_BG="#3A3A3E",
        UI_DISABLED_ON="#929297",
        UI_HEADING_ACTIVE="#3A3A3F",
        UI_SCROLL="#45454B",
        UI_SCROLL_ACTIVE="#5A5A61",
        UI_ERROR_BG="#4A2628",
        UI_ERROR_TEXT="#FFA8A8",
        UI_STATUS_BG="#4A3A24",
        UI_EDIT_BG="#3D3A22",
        UI_POPUP_LINE="#66666B",
    ),
    "matcha": dict(
        UI_BLUE="#55732F",
        UI_BLUE_DARK="#486327",
        UI_BLUE_PRESS="#3C5420",
        UI_BLUE_TEXT="#4A6628",
        UI_ON_BLUE="#FFFFFF",
        UI_BLUE_PALE="#E8F0D6",
        UI_PALE_PRESS="#D9E5BF",
        UI_WHITE="#FFFFFF",
        UI_PAGE="#F4F6EC",
        UI_TINT="#E4EAD3",
        UI_MIST_DARK="#D3DEB8",
        UI_MIST_HOVER="#C7D5A6",
        UI_MIST_PRESS="#BACB94",
        UI_MIST_SHINE="#FFFFFF",
        UI_TEXT="#23261C",
        UI_INK="#333829",
        UI_SUB="#4F5542",
        UI_NOTE="#676C59",
        UI_LINE="#8C917C",
        UI_LINE_LIGHT="#CBD0BC",
        UI_DISABLED_TEXT="#8D9180",
        UI_DISABLED_BG="#CCCFC2",
        UI_DISABLED_ON="#74776A",
        UI_HEADING_ACTIVE="#DDE1CF",
        UI_SCROLL="#C9D1B2",
        UI_SCROLL_ACTIVE="#B4BD9C",
        UI_ERROR_BG="#FDEEEE",
        UI_ERROR_TEXT="#B30000",
        UI_STATUS_BG="#FFF3E0",
        UI_EDIT_BG="#FFFDE7",
        UI_POPUP_LINE="#C9C9C9",
    ),
    "sakura": dict(
        UI_BLUE="#B8436A",
        UI_BLUE_DARK="#A33A5D",
        UI_BLUE_PRESS="#8E3251",
        UI_BLUE_TEXT="#A8375D",
        UI_ON_BLUE="#FFFFFF",
        UI_BLUE_PALE="#FCE6ED",
        UI_PALE_PRESS="#F8D3DF",
        UI_WHITE="#FFFFFF",
        UI_PAGE="#FFF4F6",
        UI_TINT="#F8E1E7",
        UI_MIST_DARK="#F7CEDA",
        UI_MIST_HOVER="#F3BFCE",
        UI_MIST_PRESS="#EEB0C2",
        UI_MIST_SHINE="#FFFFFF",
        UI_TEXT="#2A1F22",
        UI_INK="#3B2D31",
        UI_SUB="#5C494F",
        UI_NOTE="#806C72",
        UI_LINE="#997F86",
        UI_LINE_LIGHT="#DCC8CD",
        UI_DISABLED_TEXT="#9B878D",
        UI_DISABLED_BG="#D8CCCF",
        UI_DISABLED_ON="#7D6F73",
        UI_HEADING_ACTIVE="#F0D5DD",
        UI_SCROLL="#E8C3CF",
        UI_SCROLL_ACTIVE="#D9AAB9",
        UI_ERROR_BG="#FDE9E9",
        UI_ERROR_TEXT="#B30000",
        UI_STATUS_BG="#FFF3E0",
        UI_EDIT_BG="#FFFDE7",
        UI_POPUP_LINE="#C9C9C9",
    ),
}
DEFAULT_THEME = "mist"
# 選択欄に表示する名前(表示順)
THEME_LABELS = {
    "mist": "ミストブルー",
    "midnight": "ミッドナイトミスト",
    "graphite": "グラファイト琥珀",
    "matcha": "抹茶ミルク",
    "sakura": "さくらミルク",
}


def set_theme(key):
    """テーマの色を UI_〜 の名前で使えるようにする(起動時と、テーマの切り替え時に呼ぶ)。"""
    globals().update(THEMES.get(key, THEMES[DEFAULT_THEME]))


set_theme(DEFAULT_THEME)


def draw_theme_mock(canvas, colors, x, y):
    """テーマ選択の小窓に出す、画面の簡易モック(200×130)。そのテーマの色で描く。"""
    def box(x1, y1, x2, y2, fill, outline=""):
        canvas.create_rectangle(x + x1, y + y1, x + x2, y + y2, fill=fill, outline=outline)

    box(0, 0, 200, 130, colors["UI_PAGE"], colors["UI_LINE"])
    box(0, 0, 201, 14, colors["UI_BLUE"])                      # タイトルバー
    box(8, 5, 52, 9, colors["UI_ON_BLUE"])
    for left in (8, 46, 84):                                    # ボタン
        box(left, 20, left + 32, 33, colors["UI_MIST_DARK"])
        box(left + 7, 25, left + 25, 28, colors["UI_BLUE_TEXT"])
    box(8, 39, 134, 94, colors["UI_WHITE"], colors["UI_LINE_LIGHT"])   # 一覧
    box(9, 40, 134, 51, colors["UI_TINT"])
    box(9, 64, 134, 76, colors["UI_BLUE_PALE"])                 # 選択行
    for top in (44, 56, 68, 82):
        box(14, top, 40, top + 3, colors["UI_TEXT"])
        box(50, top, 120, top + 3, colors["UI_SUB"])
    box(140, 39, 192, 94, colors["UI_TINT"], colors["UI_SUB"])  # ドロップ枠
    box(154, 58, 178, 74, "", colors["UI_SUB"])
    box(58, 100, 142, 116, colors["UI_BLUE"], colors["UI_BLUE_DARK"])  # 宛名印刷ボタン
    box(84, 106, 116, 110, colors["UI_ON_BLUE"])
    box(8, 120, 192, 126, colors["UI_TINT"])                    # ログ


def apply_ui_style(root):
    """画面全体の配色(白地+淡い青)を ttk と tk の既定値に設定する。
    標準の vista テーマは色の指定を受け付けないため、clam テーマを土台にする。"""
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        return
    family = "Yu Gothic UI"
    root.configure(background=UI_PAGE)
    root.option_add("*Toplevel.background", UI_PAGE)
    # ttk ではない部品(名前の入力画面、右クリックメニュー、選択肢の一覧)の色
    for kind, bg in (("Frame", UI_PAGE), ("Label", UI_PAGE), ("Button", UI_WHITE),
                     ("Entry", UI_WHITE), ("Menu", UI_WHITE), ("TCombobox*Listbox", UI_WHITE)):
        root.option_add(f"*{kind}.background", bg)
        if kind != "Frame":
            root.option_add(f"*{kind}.foreground", UI_TEXT)
    for kind in ("Menu", "TCombobox*Listbox"):
        root.option_add(f"*{kind}.selectBackground", UI_BLUE_PALE)
        root.option_add(f"*{kind}.selectForeground", UI_TEXT)
    root.option_add("*Menu.activeBackground", UI_BLUE_PALE)
    root.option_add("*Menu.activeForeground", UI_TEXT)
    root.option_add("*Menu.selectColor", UI_TEXT)
    root.option_add("*Entry.insertBackground", UI_TEXT)
    style.configure(".", background=UI_PAGE, foreground=UI_TEXT, font=(family, 10),
                    bordercolor=UI_LINE, lightcolor=UI_WHITE, darkcolor=UI_WHITE,
                    troughcolor=UI_TINT, focuscolor=UI_BLUE)
    style.configure("TFrame", background=UI_PAGE)
    style.configure("TLabel", background=UI_PAGE, foreground=UI_TEXT)
    style.configure("TLabelframe", background=UI_PAGE, bordercolor=UI_LINE_LIGHT)
    style.configure("TLabelframe.Label", background=UI_PAGE, foreground=UI_SUB)
    style.configure("TButton", background=UI_WHITE, foreground=UI_BLUE_TEXT,
                    bordercolor=UI_BLUE_TEXT, borderwidth=2, relief="flat",
                    padding=(14, 6), font=(family, 10, "bold"), focusthickness=1)
    style.map("TButton",
              background=[("pressed", UI_PALE_PRESS), ("active", UI_BLUE_PALE)],
              foreground=[("disabled", UI_DISABLED_TEXT)],
              bordercolor=[("disabled", UI_LINE_LIGHT)])
    style.configure("Treeview", background=UI_WHITE, fieldbackground=UI_WHITE,
                    foreground=UI_TEXT, rowheight=28, borderwidth=0, font=(family, 10))
    style.map("Treeview",
              background=[("selected", UI_BLUE_PALE)],
              foreground=[("selected", UI_TEXT)])
    style.configure("Treeview.Heading", background=UI_TINT, foreground=UI_TEXT,
                    relief="flat", borderwidth=1, bordercolor=UI_LINE_LIGHT,
                    padding=(6, 6), font=(family, 10, "bold"))
    style.map("Treeview.Heading", background=[("active", UI_HEADING_ACTIVE)])
    style.configure("TEntry", fieldbackground=UI_WHITE, foreground=UI_TEXT,
                    insertcolor=UI_TEXT, bordercolor=UI_LINE, padding=4)
    style.configure("TCombobox", fieldbackground=UI_WHITE, background=UI_WHITE,
                    foreground=UI_TEXT, bordercolor=UI_LINE, arrowcolor=UI_BLUE_TEXT, padding=4)
    style.map("TCombobox", fieldbackground=[("readonly", UI_WHITE)],
              selectbackground=[("readonly", UI_WHITE)],
              selectforeground=[("readonly", UI_TEXT)])
    style.configure("TScrollbar", background=UI_SCROLL, troughcolor=UI_TINT,
                    bordercolor=UI_TINT, arrowcolor=UI_SUB)
    style.map("TScrollbar", background=[("active", UI_SCROLL_ACTIVE)])


def apply_sharp_window_icons(root, icon_path):
    """Windows のタスクバー・タイトルバーのアイコンを、icon.ico の大きいサイズから直接設定する。
    Tk の iconbitmap だけだと 32px のアイコンが拡大されてぼやけるため、
    タスクバー用(大)には64px、タイトルバー用(小)には画面の倍率に合ったサイズを指定する。"""
    if os.name != "nt" or not os.path.exists(icon_path):
        return
    try:
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        user32.LoadImageW.restype = wintypes.HANDLE
        user32.LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT,
                                      ctypes.c_int, ctypes.c_int, wintypes.UINT]
        user32.SendMessageW.restype = ctypes.c_ssize_t
        user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        root.update_idletasks()
        hwnd = user32.GetParent(root.winfo_id())
        IMAGE_ICON, LR_LOADFROMFILE = 1, 0x10
        WM_SETICON, ICON_SMALL, ICON_BIG = 0x80, 0, 1
        small_px = user32.GetSystemMetrics(49) or 16  # SM_CXSMICON
        big = user32.LoadImageW(None, icon_path, IMAGE_ICON, 64, 64, LR_LOADFROMFILE)
        small = user32.LoadImageW(None, icon_path, IMAGE_ICON, small_px, small_px, LR_LOADFROMFILE)
        if big:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_BIG, big)
        if small:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_SMALL, small)
        root._icon_handles = (big, small)  # 参照を持たせておく
    except Exception:
        pass


def apply_title_bar_color(root):
    """Windows 11 のタイトルバーを主役の青にして、アプリ名と×を白にする。
    (標準のタイトルバーの色は Tk からは変えられないため、DWM の設定を使う。
    Windows 10 以前では非対応なので、何もしない=従来の白いバーのまま)"""
    if os.name != "nt":
        return
    try:
        import ctypes
        if sys.getwindowsversion().build < 22000:
            return
        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id())
        dwm = ctypes.windll.dwmapi

        def set_attr(attr, value):
            v = ctypes.c_int(value)
            dwm.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(v), ctypes.sizeof(v))

        def bgr(color):  # "#RRGGBB" を Windows の BBGGRR の順にする
            r, g, b = _hex_to_rgb(color)
            return (b << 16) | (g << 8) | r

        light_caption = sum(_hex_to_rgb(UI_ON_BLUE)) > 382
        set_attr(20, 1 if light_caption else 0)  # ×などのボタンの色を文字に合わせる
        set_attr(35, bgr(UI_BLUE))     # タイトルバーの色
        set_attr(36, bgr(UI_ON_BLUE))  # アプリ名の文字色
        set_attr(34, bgr(UI_BLUE))     # ウィンドウの縁の色
    except Exception:
        pass


# ==================================================================
# ミスト・ボタン(UI案 C06「ブルー・ミスト(さらに早め)」)
# 左上が同系色で少し濃く、右下に向かって地の色に一致して、境界が見えなくなる。
# Tkinterの標準ボタンではグラデーションにできないため、PILで画像を作って貼る。
# ==================================================================
def _hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def make_mist_png(width, height, radius, dark, page, angle=144, stop=0.27,
                  hl_top=(4, 36), hl_left=(3, 28), hl_width=1.5, shine="#FFFFFF"):
    """グラデーションのPNGのバイト列を返す。角度は上から時計回り(CSSと同じ。135=左上→右下)。
    144度は135度より傾きが立ち、消失ライン(地の色に一致する線)が左上の角に寄る。
    stop は、始点の角から終点の角までの長さのうち、地の色に一致する位置(0.27=約27%)。
    白い反射線(UI案 F03)は上辺と左辺だけ。左上の頂点には引かず、透明から白へ少しずつ濃くして始める。
    hl_top=(始まり,白になる位置) は左端からのピクセル、hl_left は上端から、hl_width は線の太さ。"""
    import io
    import math
    from PIL import Image, ImageDraw
    c0, c1 = _hex_to_rgb(dark), _hex_to_rgb(page)
    hl = _hex_to_rgb(shine)
    grad = Image.new("RGB", (width, height), c1)
    px = grad.load()
    rad = math.radians(angle)
    dx, dy = math.sin(rad), -math.cos(rad)
    length = abs(width * dx) + abs(height * dy)
    for y in range(height):
        for x in range(width):
            t = (((x + 0.5 - width / 2) * dx + (y + 0.5 - height / 2) * dy) / length) + 0.5
            t = min(max(t / stop, 0.0), 1.0)
            px[x, y] = tuple(int(round(c0[i] + (c1[i] - c0[i]) * t)) for i in range(3))
    # 白い反射線: 上辺(左へ向かって濃くなる)と左辺(上へ向かって濃くなる)
    def ramp(v, a, b):
        return min(max((v + 0.5 - a) / (b - a), 0.0), 1.0)
    for y in range(min(height, int(math.ceil(hl_width)))):
        cover = min(max(hl_width - y, 0.0), 1.0)
        for x in range(width):
            a = ramp(x, *hl_top) * cover
            if a > 0:
                px[x, y] = tuple(int(round(px[x, y][i] + (hl[i] - px[x, y][i]) * a)) for i in range(3))
    for x in range(min(width, int(math.ceil(hl_width)))):
        cover = min(max(hl_width - x, 0.0), 1.0)
        for y in range(height):
            a = ramp(y, *hl_left) * cover
            if a > 0:
                px[x, y] = tuple(int(round(px[x, y][i] + (hl[i] - px[x, y][i]) * a)) for i in range(3))
    ss = 4  # 角を滑らかにするため4倍で描いて縮小
    mask = Image.new("L", (width * ss, height * ss), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        (0, 0, width * ss - 1, height * ss - 1), radius=radius * ss, fill=255)
    mask = mask.resize((width, height), Image.LANCZOS)
    out = Image.composite(grad, Image.new("RGB", (width, height), c1), mask)
    buf = io.BytesIO()
    out.save(buf, format="PNG")
    return buf.getvalue()


class MistButton(tk.Canvas):
    def __init__(self, parent, text, command, height=38, radius=10, pad_x=20,
                 font=("Yu Gothic UI", 10, "bold"), fg=None, **kwargs):
        try:
            bg = parent.cget("background")
        except Exception:
            bg = ttk.Style().lookup("TFrame", "background") or UI_PAGE
        f = tkfont.Font(family=font[0], size=font[1], weight=font[2] if len(font) > 2 else "normal")
        width = f.measure(text) + pad_x * 2
        super().__init__(parent, width=width, height=height, highlightthickness=0,
                         bg=bg, cursor="hand2", takefocus=True, **kwargs)
        self.command = command
        self.text = text
        self.font = font
        self.fg = fg or UI_BLUE_TEXT
        self.bw, self.bh = width, height
        self._page = bg
        self._photos = {}
        for key, dark in (("normal", UI_MIST_DARK), ("hover", UI_MIST_HOVER), ("press", UI_MIST_PRESS)):
            data = make_mist_png(width, height, radius, dark, bg, shine=UI_MIST_SHINE)
            self._photos[key] = tk.PhotoImage(data=data)
        self._draw("normal")
        self.bind("<Enter>", lambda e: self._draw("hover"))
        self.bind("<Leave>", lambda e: self._draw("normal"))
        self.bind("<ButtonPress-1>", lambda e: (self.focus_set(), self._draw("press")))
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<FocusIn>", lambda e: self._draw("normal", focus=True))
        self.bind("<FocusOut>", lambda e: self._draw("normal"))
        self.bind("<Return>", lambda e: self._invoke())
        self.bind("<space>", lambda e: self._invoke())

    def _draw(self, state, focus=False):
        self.delete("all")
        self.create_image(0, 0, image=self._photos[state], anchor="nw")
        if focus or self.focus_get() is self:
            self.create_rectangle(3, 3, self.bw - 3, self.bh - 3, outline=UI_BLUE, dash=(2, 2))
        self.create_text(self.bw / 2, self.bh / 2, text=self.text, font=self.font, fill=self.fg)

    def _invoke(self):
        if self.command:
            self.command()

    def _on_release(self, event):
        self._draw("hover")
        if 0 <= event.x <= self.bw and 0 <= event.y <= self.bh:
            self._invoke()


def new_button(parent, text, command, small=False):
    """画面のボタン。ミスト・ボタンを作れないとき(PILが使えない等)は、標準のボタンにする"""
    try:
        if small:
            return MistButton(parent, text, command, height=32, radius=8, pad_x=14)
        return MistButton(parent, text, command)
    except Exception:
        return ttk.Button(parent, text=text, command=command)


# ==================================================================
# 丸み・立体感のあるボタン(Canvas製)
# ==================================================================
class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command, width=280, height=52, radius=16,
                 fill=None, hover=None, press=None,
                 disabled_fill=None, border=None, edge_highlight=None,
                 font=("Yu Gothic UI", 18, "bold"), fg=None, **kwargs):
        try:
            bg = parent.cget("background")
        except Exception:
            bg = ttk.Style().lookup("TFrame", "background") or UI_PAGE
        super().__init__(parent, width=width, height=height, highlightthickness=0, bg=bg, **kwargs)
        self.command = command
        self.text = text
        self.font = font
        self.fg = fg or UI_ON_BLUE
        self.width = width
        self.height = height
        self.radius = radius
        self.fill = fill or UI_BLUE
        self.hover = hover or UI_BLUE_DARK
        self.press = press or UI_BLUE_PRESS
        self.disabled_fill = disabled_fill or UI_DISABLED_BG
        self.border = border or UI_BLUE_DARK
        self.edge_highlight = edge_highlight or UI_ON_BLUE
        self.enabled = True

        self._draw(self.fill)
        self.bind("<Enter>", lambda e: self._draw(self.hover) if self.enabled else None)
        self.bind("<Leave>", lambda e: self._draw(self.fill) if self.enabled else None)
        self.bind("<ButtonPress-1>", lambda e: self._draw(self.press) if self.enabled else None)
        self.bind("<ButtonRelease-1>", self._on_release)

    def _round_rect(self, x1, y1, x2, y2, r, **kwargs):
        points = [
            x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
            x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
            x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
        ]
        return self.create_polygon(points, smooth=True, **kwargs)

    def _draw(self, color):
        self.delete("all")
        # クール案の"シャープで技術的な"印象に寄せた描画:
        # やわらかい艶(グロス)や厚みのある影のブロックはやめて、
        # 縁取りのはっきりした平面的な角丸矩形1枚だけで構成する。
        self._round_rect(2, 2, self.width - 2, self.height - 2, self.radius,
                          fill=color, outline=self.border, width=2)
        self.create_text(self.width / 2, (self.height - 4) / 2 + 2,
                          text=self.text, font=self.font,
                          fill=self.fg if self.enabled else UI_DISABLED_ON)

    def _on_release(self, event):
        if not self.enabled:
            return
        self._draw(self.hover)
        if 0 <= event.x <= self.width and 0 <= event.y <= self.height:
            if self.command:
                self.command()

    def set_enabled(self, enabled):
        self.enabled = enabled
        self._draw(self.fill if enabled else self.disabled_fill)


# ==================================================================
# GUI
# ==================================================================
class App:
    EDITABLE_COLUMNS = ("name", "addr")

    def __init__(self, root):
        self.root = root
        root.title("宛名印刷")
        root.geometry("1040x660")
        root.minsize(900, 560)
        self._apply_window_icon(root)
        root.after(100, lambda: apply_title_bar_color(root))

        self.store = load_store()
        # 色は部品を作る前に決める(テーマを切り替えたときは画面を作り直す)
        set_theme(self.store["theme"])
        apply_ui_style(root)
        load_warning = self.store.pop("load_warning", None)
        if load_warning:
            root.after(300, lambda: messagebox.showwarning("設定ファイル", load_warning, parent=root))
        self.settings = dict(self.store["current"])
        self.slot_mode = self.store.get("slot_mode", DEFAULT_SLOT_MODE)
        if self.slot_mode not in SLOT_KEYS_BY_MODE:
            self.slot_mode = DEFAULT_SLOT_MODE
        # 出力様式(Word / PDF)。アプリ共通の設定で、用紙設定のプリセットには含めない
        self.output_format = self.store.get("output_format", DEFAULT_OUTPUT_FORMAT)
        if self.output_format not in OUTPUT_FORMAT_EXT:
            self.output_format = DEFAULT_OUTPUT_FORMAT

        self.files = []
        self.records = []
        self.skip_slots = set()  # スキップする枠(0始まりの通し番号。1枚目のみ有効)
        self.row_to_ref = {}
        self.edit_popup = None
        self.busy = 0  # 読み込み・出力中の処理の数(この間はテーマを切り替えない)
        self.out_var = tk.StringVar(value=default_output_path(self.output_format))

        self._build_ui()
        self.draw_drop_icon()
        self.reload_default()

    def _build_ui(self):
        """画面の部品を作る。テーマを切り替えたときは、部品を消してもう一度呼ぶ。
        読み込んだデータなどは self に持っているので、ここでは初期化しない。"""
        root = self.root

        # ---- ボタン行 ----
        btn_row = ttk.Frame(root)
        btn_row.pack(fill="x", padx=10, pady=(10, 4))
        new_button(btn_row, "ファイル読込", self.add_files_dialog).pack(side="left", padx=(0, 6))
        new_button(btn_row, "フォルダごと読込", self.add_folder_dialog).pack(side="left", padx=(0, 6))
        new_button(btn_row, "宛名データ入れ読込", self.reload_default_with_prompt).pack(side="left", padx=(0, 6))
        new_button(btn_row, "クリア", self.clear_files).pack(side="left", padx=(0, 6))
        new_button(btn_row, "使い方", self.show_usage).pack(side="right")
        new_button(btn_row, "テーマ", self.open_theme_picker).pack(side="right", padx=(0, 6))
        new_button(btn_row, "用紙設定...", self.open_paper_settings).pack(side="right", padx=(0, 6))
        self.count_label = ttk.Label(btn_row, text="0件のファイル")
        self.count_label.pack(side="right", padx=(0, 10))

        # ---- 中央エリア ----
        mid = ttk.Frame(root)
        mid.pack(fill="both", expand=True, padx=10, pady=(0, 6))

        right_frame = ttk.Frame(mid, width=360)
        right_frame.pack(side="right", fill="y")
        right_frame.pack_propagate(False)

        preview_frame = ttk.LabelFrame(right_frame, text="選択した枠のプレビュー(実寸イメージ)", relief="solid")
        preview_frame.pack(side="bottom", fill="x", pady=(8, 0))
        self.canvas = tk.Canvas(preview_frame, bg="white",
                                 highlightthickness=1, highlightbackground="#999999")
        self.canvas.pack(padx=8, pady=8, fill="x")
        self.update_canvas_size()

        DROP_ZONE_BG = UI_TINT

        self.drop_frame = tk.Frame(
            right_frame,
            relief="solid",
            borderwidth=1,
            highlightthickness=1,
            highlightbackground=UI_LINE_LIGHT,
            bg=DROP_ZONE_BG,
        )
        self.drop_frame.pack(side="top", fill="both", expand=True)

        # 内側の太い破線枠(Canvasで描画。リサイズに追従して再描画・中央寄せ)
        self.drop_dash_canvas = tk.Canvas(
            self.drop_frame, highlightthickness=0, bg=DROP_ZONE_BG
        )
        self.drop_dash_canvas.pack(fill="both", expand=True)

        drop_inner = tk.Frame(self.drop_dash_canvas, bg=DROP_ZONE_BG)
        self._drop_inner_window = self.drop_dash_canvas.create_window(
            0, 0, window=drop_inner, anchor="center"
        )
        self.drop_inner = drop_inner

        def _redraw_drop_dash(event=None):
            c = self.drop_dash_canvas
            c.delete("dash_border")
            w = c.winfo_width()
            h = c.winfo_height()
            inset = 14
            if w > inset * 2 and h > inset * 2:
                c.create_rectangle(
                    inset, inset, w - inset, h - inset,
                    outline=UI_SUB, width=3, dash=(10, 6),
                    tags="dash_border",
                )
            c.coords(self._drop_inner_window, w // 2, h // 2)

        self.drop_dash_canvas.bind("<Configure>", _redraw_drop_dash)

        self.drop_icon = tk.Canvas(drop_inner, width=72, height=48,
                                    highlightthickness=0, bg=DROP_ZONE_BG)
        self.drop_icon.pack(pady=(0, 10))

        self.drop_label = tk.Label(
            drop_inner,
            text=self._drop_zone_text(),
            bg=DROP_ZONE_BG,
            fg=UI_INK,
            justify="center",
            wraplength=300,
        )
        self.drop_label.pack()

        self._dnd_widgets = [self.drop_frame, self.drop_dash_canvas, drop_inner,
                              self.drop_icon, self.drop_label]
        if DND_AVAILABLE:
            for w in self._dnd_widgets:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.on_drop)

        tree_frame = ttk.Frame(mid, relief="solid", borderwidth=1)
        tree_frame.pack(side="left", fill="both", expand=True, padx=(0, 10))

        tree_list_frame = ttk.Frame(tree_frame)

        add_addr_row = ttk.Frame(tree_frame)
        add_addr_row.pack(side="bottom", fill="x", padx=4, pady=4)
        new_button(add_addr_row, "+ 空白の住所を追加", self.add_blank_row, small=True).pack(side="left")

        tree_list_frame.pack(side="top", fill="both", expand=True)

        columns = ("order", "file", "slot", "name", "addr", "status")
        self.tree = ttk.Treeview(tree_list_frame, columns=columns, show="headings")
        self.tree.heading("order", text="順番")
        self.tree.heading("file", text="ファイル")
        self.tree.heading("slot", text="枠 ▼",
                          command=lambda: self.show_slot_menu(
                              self.root.winfo_pointerx(), self.root.winfo_pointery()))
        self.tree.heading("name", text="氏名(ダブルクリックで編集)")
        self.tree.heading("addr", text="住所(ダブルクリックで編集)")
        self.tree.heading("status", text="状態")
        # 列境界をドラッグしたとき、境界の左側の列の幅だけが変わるようにする
        # (stretch=False: ウィンドウ幅の変化で他の列が勝手に伸縮しない)。
        # 列の合計幅が枠を超えた分は、下の横スクロールバーで確認できる。
        self.tree.column("order", width=40, minwidth=30, anchor="center", stretch=False)
        self.tree.column("file", width=100, minwidth=40, stretch=False)
        self.tree.column("slot", width=70, minwidth=30, anchor="center", stretch=False)
        self.tree.column("name", width=130, minwidth=40, stretch=False)
        self.tree.column("addr", width=180, minwidth=40, stretch=False)
        self.tree.column("status", width=100, minwidth=40, stretch=False)
        self.tree.tag_configure("error", background=UI_ERROR_BG, foreground=UI_ERROR_TEXT)
        self.tree.bind("<<TreeviewSelect>>", self.on_select_row)
        self.tree.bind("<Double-1>", self.on_double_click)
        self.tree.bind("<Button-3>", self.show_tree_context_menu)

        self.tree_menu = tk.Menu(self.root, tearoff=0)
        self.tree_menu.add_command(label="住所をコピー", command=self.copy_selected_row)
        self.tree_menu.add_command(label="住所を削除", command=self.delete_selected_row)

        # 「枠」見出しのメニュー(1ファイルから作る宛名の数)
        self.slot_mode_var = tk.IntVar(value=self.slot_mode)
        self.slot_menu = tk.Menu(self.root, tearoff=0)
        for _m, _text in SLOT_MODE_LABELS.items():
            self.slot_menu.add_radiobutton(
                label=_text, value=_m, variable=self.slot_mode_var,
                command=self.on_slot_mode_selected)

        tree_list_frame.columnconfigure(0, weight=1)
        tree_list_frame.rowconfigure(0, weight=1)
        tree_vsb = ttk.Scrollbar(tree_list_frame, orient="vertical", command=self.tree.yview)
        tree_hsb = ttk.Scrollbar(tree_list_frame, orient="horizontal", command=self.tree.xview)

        def _xscroll(first, last):
            # 列が枠からはみ出しているときだけ、下に横スクロールバーを表示する
            tree_hsb.set(first, last)
            if float(first) <= 0.0 and float(last) >= 1.0:
                tree_hsb.grid_remove()
            else:
                tree_hsb.grid()

        self.tree.configure(yscrollcommand=tree_vsb.set, xscrollcommand=_xscroll)
        self.tree.grid(row=0, column=0, sticky="nsew")
        tree_vsb.grid(row=0, column=1, sticky="ns")
        tree_hsb.grid(row=1, column=0, sticky="ew")
        tree_hsb.grid_remove()

        self.draw_placeholder()

        # ---- 実行ボタン(中央)+ 出力ファイル(ボタンの右の空きスペース) ----
        bottom_row = ttk.Frame(root)
        bottom_row.pack(fill="x", padx=10, pady=(4, 10))
        bottom_row.columnconfigure(0, weight=1, uniform="side")
        bottom_row.columnconfigure(1, weight=0)
        bottom_row.columnconfigure(2, weight=1, uniform="side")

        run_btn_frame = ttk.Frame(bottom_row)
        run_btn_frame.grid(row=0, column=1)
        self.run_btn = RoundedButton(run_btn_frame, "宛名印刷", self.run_clicked,
                                      width=320, height=54, radius=8)
        self.run_btn.pack()

        frm_out = ttk.Frame(bottom_row)
        frm_out.grid(row=0, column=2, sticky="ew", padx=(16, 0))
        head_row = ttk.Frame(frm_out)
        head_row.pack(fill="x")
        self.out_label = ttk.Label(head_row, text=self._out_label_text())
        self.out_label.pack(side="left", anchor="s")
        row_out = ttk.Frame(frm_out)
        row_out.pack(fill="x", pady=(2, 0))
        ttk.Entry(row_out, textvariable=self.out_var).pack(side="left", fill="x", expand=True)
        new_button(row_out, "参照...", self.browse_output, small=True).pack(side="left", padx=(6, 0))

        # ---- ログ ----
        self.log = scrolledtext.ScrolledText(
            root, height=2, state="disabled", background=UI_TINT, foreground=UI_INK,
            relief="flat", borderwidth=0, highlightthickness=1,
            highlightbackground=UI_LINE_LIGHT, highlightcolor=UI_LINE_LIGHT,
            font=("Yu Gothic UI", 10))
        self.log.pack(fill="x", padx=10, pady=(0, 10))

    def _out_label_text(self):
        return f"出力ファイル({DEFAULT_OUTPUT_BASENAME}{OUTPUT_FORMAT_EXT[self.output_format]}):"

    def set_output_format(self, fmt):
        """出力様式(Word / PDF)を切り替える。出力ファイル欄の拡張子とラベルも合わせる
        (欄に入っている保存先のフォルダ・ファイル名はそのまま、拡張子だけ替える)。"""
        if fmt not in OUTPUT_FORMAT_EXT or fmt == self.output_format:
            return
        old_ext = OUTPUT_FORMAT_EXT[self.output_format]
        new_ext = OUTPUT_FORMAT_EXT[fmt]
        self.output_format = fmt
        self.store["output_format"] = fmt
        cur = self.out_var.get().strip()
        if not cur:
            self.out_var.set(default_output_path(fmt))
        else:
            base, ext = os.path.splitext(cur)
            if ext.lower() == old_ext:
                self.out_var.set(base + new_ext)
        self.out_label.config(text=self._out_label_text())

    def _apply_window_icon(self, root):
        """スクリプトと同じフォルダにある icon.ico をウィンドウ・タスクバーの
        アイコンとして設定する。ファイルが無い/読み込めない場合は何もしない
        (アイコンが原因でアプリが起動できなくなることを避けるため)。"""
        icon_path = get_icon_path()
        if os.path.exists(icon_path):
            try:
                root.iconbitmap(icon_path)
            except Exception:
                pass
            root.after(150, lambda: apply_sharp_window_icons(root, icon_path))

    def draw_drop_icon(self):
        """ドラッグ&ドロップ枠に表示する封筒アイコンを描画する
        (「UI案Aクール」で使用したシンプルな線画封筒)。"""
        c = self.drop_icon
        c.delete("all")
        color = UI_SUB

        canvas_w, canvas_h = 72, 48
        w, h = 56, 38
        x0 = (canvas_w - w) / 2
        y0 = (canvas_h - h) / 2
        x1, y1 = x0 + w, y0 + h
        cx = (x0 + x1) / 2

        # 封筒の本体(矩形の輪郭のみ)
        c.create_rectangle(x0, y0, x1, y1, outline=color, width=2)
        # 封筒のフタ(ハの字の折り返し線)
        c.create_line(x0, y0, cx, y1 - 4, fill=color, width=2)
        c.create_line(x1, y0, cx, y1 - 4, fill=color, width=2)

    def _drop_zone_text(self):
        if DND_AVAILABLE:
            return "ここに Excelファイル(.xlsx/.xlsm/.xls)\nまたはフォルダを\nドラッグ&ドロップ"
        return "この環境ではドラッグ&ドロップが\n使用できません。\n\n上のボタンから追加してください。"

    def show_tree_context_menu(self, event):
        """データ一覧を右クリックしたときに、住所のコピー/削除メニューを表示する。
        見出し「枠」を右クリックしたときは、宛名の数の選択メニューを表示する。"""
        if self.tree.identify_region(event.x, event.y) == "heading":
            if self.tree.identify_column(event.x) == "#3":
                self.show_slot_menu(event.x_root, event.y_root)
            return
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        if row_id not in self.tree.selection():
            self.tree.selection_set(row_id)
        try:
            self.tree_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.tree_menu.grab_release()

    def show_slot_menu(self, x_root, y_root):
        self.slot_mode_var.set(self.slot_mode)
        try:
            self.slot_menu.tk_popup(x_root, y_root)
        finally:
            self.slot_menu.grab_release()

    # -------------------- テーマ --------------------
    def open_theme_picker(self):
        """テーマを、名前と画面の簡易モックから選ぶ小窓を開く。"""
        if self.busy:
            messagebox.showinfo("テーマ", "読み込み・出力が終わってから切り替えてください。", parent=self.root)
            return
        self.cancel_edit()
        dlg = tk.Toplevel(self.root)
        dlg.title("テーマ選択")
        dlg.resizable(False, False)
        dlg.transient(self.root)
        body = ttk.Frame(dlg, padding=10)
        body.pack()

        def choose(key):
            dlg.destroy()
            self.apply_theme(key)

        current = self.store.get("theme", DEFAULT_THEME)
        for i, (key, label) in enumerate(THEME_LABELS.items()):
            card = tk.Canvas(body, width=216, height=166, background=UI_PAGE, cursor="hand2",
                             takefocus=True, highlightthickness=2,
                             highlightbackground=UI_PAGE, highlightcolor=UI_BLUE_TEXT)
            card.grid(row=i // 3, column=i % 3, padx=4, pady=4)
            draw_theme_mock(card, THEMES[key], 10, 8)
            if key == current:
                card.create_rectangle(6, 4, 214, 142, outline=UI_BLUE_TEXT, width=3)
            card.create_text(110, 156, text=("✓ " if key == current else "") + label,
                             fill=UI_TEXT, font=("Yu Gothic UI", 10, "bold"))
            card.bind("<ButtonRelease-1>", lambda e, k=key: choose(k))
            card.bind("<Return>", lambda e, k=key: choose(k))
            card.bind("<space>", lambda e, k=key: choose(k))
            if key == current:
                card.focus_set()

        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + 70
        dlg.geometry(f"+{max(0, x)}+{max(0, y)}")
        try:
            dlg.grab_set()
        except tk.TclError:
            pass

    def apply_theme(self, key):
        """テーマを保存し、作業中の内容を引き継いで画面をすぐに作り直す。"""
        if key not in THEMES or key == self.store.get("theme"):
            return
        self.cancel_edit()
        self.store["theme"] = key
        save_error = None
        try:
            save_store(self.store)
        except Exception as e:
            save_error = e

        # 部品の側にしかない状態を控える
        log_text = self.log.get("1.0", "end-1c")
        count_text = self.count_label.cget("text")
        widths = {c: self.tree.column(c, "width") for c in self.tree["columns"]}
        rows = self.tree.get_children()
        selected = [rows.index(r) for r in self.tree.selection()]
        xview, yview = self.tree.xview()[0], self.tree.yview()[0]

        for child in self.root.winfo_children():
            child.destroy()
        set_theme(key)
        apply_ui_style(self.root)
        self._build_ui()
        self.draw_drop_icon()
        apply_title_bar_color(self.root)

        self.count_label.configure(text=count_text)
        self.log.configure(state="normal")
        self.log.insert("end", log_text + ("\n" if log_text else ""))
        self.log.see("end")
        self.log.configure(state="disabled")
        for column, width in widths.items():
            self.tree.column(column, width=width)
        self._render_tree()
        rows = self.tree.get_children()
        self.tree.selection_set([rows[i] for i in selected if i < len(rows)])
        self.root.update_idletasks()
        self.tree.xview_moveto(xview)
        self.tree.yview_moveto(yview)

        if save_error:
            self.log_write(f"[注意] テーマを保存できませんでした(次回の起動には反映されません): {save_error}")
        else:
            self.log_write(f"テーマを「{THEME_LABELS[key]}」にしました。")

    def on_slot_mode_selected(self):
        new_mode = self.slot_mode_var.get()
        if new_mode == self.slot_mode:
            return
        self.slot_mode = new_mode
        self.store["slot_mode"] = new_mode
        try:
            save_store(self.store)
        except Exception as e:
            self.log_write(f"[注意] 「枠」の設定を保存できませんでした: {e}")
        self._render_tree()
        self.log_write(f"1ファイルから作る宛名を「{SLOT_MODE_LABELS[new_mode]}」に切り替えました。")

    def _render_tree(self):
        """self.records と現在の「枠」設定から一覧を作り直す(修正済みの内容は保持される)"""
        self.cancel_edit()
        self.tree.delete(*self.tree.get_children())
        self.row_to_ref = {}
        order_num = 1
        for rec, label_key, label in iter_active_labels(self.records, self.slot_mode):
            status = "OK" if not label["_error"] else f"エラー: {label['_error']}"
            row_tags = ["error"] if label["_error"] else []
            if order_num % 2 == 0:
                row_tags.append("oddrow")
            slot_text = "" if rec.get("_blank") else SLOT_DISPLAY.get(label_key, "")
            row_id = self.tree.insert(
                "", "end",
                values=(order_num, rec["_source_file"], slot_text,
                        label["氏名"].replace("\n", " / "),
                        label["住所"].replace("\n", " / "),
                        status),
                tags=tuple(row_tags),
            )
            self.row_to_ref[row_id] = (rec, label_key)
            order_num += 1
        self.draw_placeholder()

    def delete_selected_row(self):
        """ツリービューで選択した住所を削除"""
        self.cancel_edit()
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("確認", "削除する住所を選択してください。")
            return
        
        row_id = sel[0]
        if row_id not in self.row_to_ref:
            return
        
        # 印刷対象から外す(削除済みの印を付ける)
        rec, label_key = self.row_to_ref[row_id]
        rec[label_key]["_deleted"] = True

        # ツリーから行を削除
        self.tree.delete(row_id)
        
        # row_to_ref から削除
        del self.row_to_ref[row_id]
        
        # プレビューをクリア
        self.draw_placeholder()

    def add_blank_row(self):
        """データ一覧の下にある「+ 空白の住所を追加」ボタン用の処理。
        ファイル・枠・氏名・住所は空欄のデータを1件差し込む。
        氏名・住所はダブルクリックすればその場で入力できる。"""
        self.cancel_edit()
        new_rec = {
            "_source_file": "",
            "_path": None,
            "_only_key": "label1",
            "_blank": True,
            "label1": {"氏名": "", "住所": "", "_flag": "", "_error": "宛名・住所ともに空でした"},
        }
        self.records.append(new_rec)
        self._render_tree()
        children = self.tree.get_children()
        if children:
            self.tree.selection_set(children[-1])
            self.tree.see(children[-1])
        self.log_write("空白の住所を追加しました。氏名・住所の欄をダブルクリックして入力してください。")

    def copy_selected_row(self):
        """ツリービューで選択した住所をコピーして一覧に追加"""
        self.cancel_edit()
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("確認", "コピーする住所を選択してください。")
            return

        row_id = sel[0]
        if row_id not in self.row_to_ref:
            return

        rec, label_key = self.row_to_ref[row_id]
        label = rec[label_key]

        new_rec = {
            "_source_file": rec["_source_file"],
            "_path": rec["_path"],
            "_only_key": label_key,
            "_blank": bool(rec.get("_blank")),
            label_key: {
                "氏名": label["氏名"],
                "住所": label["住所"],
                "_flag": label.get("_flag", ""),
                "_error": label.get("_error", ""),
            },
        }
        self.records.append(new_rec)
        self._render_tree()
        children = self.tree.get_children()
        if children:
            self.tree.selection_set(children[-1])
            self.tree.see(children[-1])
        self.log_write(f"'{label['氏名']}' をコピーしました。")

    # -------------------- ファイル一覧の管理 --------------------
    def on_drop(self, event):
        paths = self.root.tk.splitlist(event.data)
        self._add_paths(paths)

    def add_files_dialog(self):
        paths = filedialog.askopenfilenames(
            title="Excelファイルを選択",
            filetypes=[("Excelファイル", "*.xlsx *.xlsm *.xls")],
        )
        if paths:
            self._add_paths(paths)

    def add_folder_dialog(self):
        d = filedialog.askdirectory(title="フォルダを選択")
        if d:
            self._add_paths([d])

    def create_default_folder(self):
        """アプリ(.pyw / exe)と同じ場所に「宛名データ入れ」フォルダを作成する(確認付き)。作成したらTrue"""
        if not messagebox.askyesno("宛名データ入れ", "宛名データ入れ を作成します。(はい/いいえ)"):
            return False
        try:
            os.makedirs(DEFAULT_INPUT_DIR, exist_ok=True)
            self.log_write(f"[情報] フォルダを作成しました: {DEFAULT_INPUT_DIR}")
            messagebox.showinfo(
                "宛名データ入れ",
                f"「宛名データ入れ」フォルダを作成しました。\n{DEFAULT_INPUT_DIR}\n\n"
                "受注業務連絡票のExcelファイルをこの中に入れてください。")
            return True
        except Exception as e:
            self.log_write(f"[エラー] フォルダを作成できませんでした: {e}")
            messagebox.showerror("エラー", f"フォルダを作成できませんでした:\n{e}")
            return False

    def reload_default_with_prompt(self):
        """「宛名データ入れ読込」ボタン。フォルダが無ければ作成を確認する(作成直後は中身が空なので読込まない)"""
        if os.path.isdir(DEFAULT_INPUT_DIR):
            self.reload_default()
        else:
            self.create_default_folder()

    def show_usage(self):
        """使い方を別ウィンドウで表示する。左に■ごとの目次(全部表示)、右に選んだ節の中身。"""
        win = tk.Toplevel(self.root)
        win.title("使い方")
        win.geometry("1000x700")
        win.minsize(760, 480)
        win.transient(self.root)
        win._imgs = []  # PhotoImageは参照を持たせておかないと消えてしまうため

        # USAGE_TEXT を「タイトル」と「■ごとの節」に分ける
        title_lines, sections = [], []
        for ln in USAGE_TEXT.split("\n"):
            if ln.startswith("■"):
                sections.append([ln[1:].strip(), []])
            elif sections:
                sections[-1][1].append(ln)
            else:
                title_lines.append(ln)
        title = "\n".join(title_lines).strip()

        btn_row = ttk.Frame(win)
        btn_row.pack(side="bottom", fill="x", pady=6)
        ttk.Button(btn_row, text="閉じる", command=win.destroy).pack(side="right", padx=12)

        body_frame = ttk.Frame(win)
        body_frame.pack(side="top", fill="both", expand=True, padx=10, pady=(10, 0))

        # ---- 左: 目次(すべて表示。クリックまたは↑↓キーで右に表示) ----
        left = ttk.Frame(body_frame, width=320)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)
        ttk.Label(left, text=title, font=("Yu Gothic UI", 12, "bold")).pack(anchor="w", pady=(0, 6))
        toc = tk.Listbox(
            left, font=("Yu Gothic UI", 11), activestyle="none", exportselection=False,
            relief="flat", borderwidth=0, highlightthickness=1,
            highlightbackground=UI_LINE_LIGHT, highlightcolor=UI_BLUE,
            background=UI_WHITE, foreground=UI_TEXT,
            selectbackground=UI_BLUE_PALE, selectforeground=UI_BLUE_TEXT)
        toc.pack(side="top", fill="both", expand=True)
        for head, _ in sections:
            toc.insert("end", " " + head)

        # ---- 右: 選んだ節の中身 ----
        txt = scrolledtext.ScrolledText(
            body_frame, wrap="word", font=("Yu Gothic UI", 11), padx=14, pady=10,
            spacing1=1, spacing3=1, cursor="arrow", relief="flat", borderwidth=0,
            highlightthickness=1, highlightbackground=UI_LINE_LIGHT,
            background=UI_WHITE, foreground=UI_TEXT)
        txt.pack(side="left", fill="both", expand=True, padx=(10, 0))
        txt.tag_configure("hdr", font=("Yu Gothic UI", 13, "bold"), foreground=UI_BLUE_TEXT,
                          spacing1=2, spacing3=8)

        def show_section(i):
            head, body_lines = sections[i]
            body = "\n".join(body_lines).strip("\n")
            txt.configure(state="normal")
            txt.delete("1.0", "end")
            txt.insert("end", head + "\n", "hdr")
            # 説明画像。画像のある節は、画像の説明文だけを表示する
            loaded = 0
            for prefix, keys in USAGE_SECTION_IMAGES.items():
                if not head.startswith(prefix):
                    continue
                for key in keys:
                    photo = load_usage_photo(win, key)
                    if photo is None:
                        continue
                    win._imgs.append(photo)
                    loaded += 1
                    txt.image_create("end", image=photo, pady=6)
                    txt.insert("end", "\n")
            if loaded == 0:  # 画像が無い節(または読み込めなかったとき)は本文を表示
                txt.insert("end", body + "\n")
            txt.configure(state="disabled")
            txt.yview_moveto(0)

        def on_select(event=None):
            sel = toc.curselection()
            if sel:
                show_section(sel[0])

        toc.bind("<<ListboxSelect>>", on_select)
        if sections:
            toc.selection_set(0)
            toc.focus_set()
            show_section(0)

    def reload_default(self):
        if os.path.isdir(DEFAULT_INPUT_DIR):
            self.clear_files()
            self._add_paths([DEFAULT_INPUT_DIR])
        else:
            self.log_write(f"[注意] 宛名データ入れ が見つかりません: {DEFAULT_INPUT_DIR}")

    def clear_files(self):
        self.cancel_edit()
        self.files = []
        self.records = []
        self.tree.delete(*self.tree.get_children())
        self.row_to_ref = {}
        self.count_label.configure(text="0件のファイル")
        self.draw_placeholder()

    def _add_paths(self, paths):
        added = []
        for p in paths:
            p = p.strip("{}")
            if os.path.isdir(p):
                for f in find_input_files_in_dir(p):
                    if f not in self.files:
                        self.files.append(f)
                        added.append(f)
            elif os.path.isfile(p):
                ext = os.path.splitext(p)[1].lower()
                if ext in SUPPORTED_EXTS and not os.path.basename(p).startswith("~$"):
                    if p not in self.files:
                        self.files.append(p)
                        added.append(p)
                else:
                    self.log_write(f"[注意] 未対応のファイルを無視しました: {os.path.basename(p)}")
        if added:
            self.refresh_preview()

    # -------------------- プレビュー抽出 --------------------
    def refresh_preview(self):
        self.count_label.configure(text=f"{len(self.files)}件のファイル")
        self.run_btn.set_enabled(False)
        self.busy += 1
        thread = threading.Thread(target=self._extract_preview, daemon=True)
        thread.start()

    def _extract_preview(self):
        records = []
        for f in self.files:
            try:
                recs = extract_one_file(f)
                records.extend(recs)
            except Exception as e:
                self.log_write(f"[エラー] {os.path.basename(f)}: {e}")

        def _apply():
            self.busy -= 1
            self.records = records
            self._render_tree()
            self.run_btn.set_enabled(True)
        self.root.after(0, _apply)

    def on_select_row(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        ref = self.row_to_ref.get(sel[0])
        if ref is None:
            self.draw_placeholder()
            return
        rec, label_key = ref
        label = rec[label_key]
        self.draw_label_preview(label["氏名"], label["住所"])

    # -------------------- 一覧の編集(枠無しポップアップ) --------------------
    def cancel_edit(self):
        if self.edit_popup is not None:
            try:
                self.edit_popup.destroy()
            except tk.TclError:
                pass
            self.edit_popup = None

    def show_status_popup(self, row_id, column):
        """状態欄をダブルクリックしたとき、エラー内容の全文を表示する(読み取り専用)"""
        if row_id not in self.row_to_ref:
            return
        rec, label_key = self.row_to_ref[row_id]
        label = rec[label_key]
        raw_value = label.get("_error") or "OK(エラーなし)"

        bbox = self.tree.bbox(row_id, column)
        if not bbox:
            return
        x, y, _w, _h = bbox
        abs_x = self.tree.winfo_rootx() + x
        abs_y = self.tree.winfo_rooty() + y

        popup = tk.Toplevel(self.root)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        popup.configure(bg=UI_STATUS_BG)

        lines = raw_value.split("\n") if raw_value else [""]
        n_lines = max(2, len(lines) + 1)
        max_len = max([len(s) for s in lines] + [24])

        text_widget = tk.Text(
            popup, wrap="word", bd=0, highlightthickness=1,
            highlightbackground=UI_POPUP_LINE, font=("Yu Gothic UI", 12),
            bg=UI_STATUS_BG, fg=UI_TEXT, insertbackground=UI_TEXT, width=min(max_len + 6, 60), height=n_lines,
        )
        text_widget.pack(padx=6, pady=6)
        text_widget.insert("1.0", raw_value)
        text_widget.tag_add("sel", "1.0", "end")
        text_widget.focus()

        popup.geometry(f"+{abs_x}+{abs_y}")
        self.edit_popup = popup

        def close(event=None):
            self.cancel_edit()
            return "break"

        text_widget.bind("<Key>", close)
        text_widget.bind("<Escape>", close)
        text_widget.bind("<Return>", close)
        text_widget.bind("<FocusOut>", close)

    def on_double_click(self, event):
        self.cancel_edit()
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        row_id = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        if not row_id or row_id not in self.row_to_ref:
            return
        col_index = int(column.replace("#", "")) - 1
        columns = self.tree["columns"]
        col_name = columns[col_index]

        if col_name == "status":
            self.show_status_popup(row_id, column)
            return

        if col_name not in self.EDITABLE_COLUMNS:
            return

        rec, label_key = self.row_to_ref[row_id]
        label = rec[label_key]
        raw_value = label["氏名"] if col_name == "name" else label["住所"]

        bbox = self.tree.bbox(row_id, column)
        if not bbox:
            return
        x, y, _w, _h = bbox
        abs_x = self.tree.winfo_rootx() + x
        abs_y = self.tree.winfo_rooty() + y

        popup = tk.Toplevel(self.root)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        popup.configure(bg=UI_EDIT_BG)

        lines = raw_value.split("\n") if raw_value else [""]
        n_lines = max(2, len(lines) + 1)
        max_len = max([len(s) for s in lines] + [24])

        text_widget = tk.Text(
            popup, wrap="word", bd=0, highlightthickness=1,
            highlightbackground=UI_POPUP_LINE, font=("Yu Gothic UI", 12),
            bg=UI_EDIT_BG, fg=UI_TEXT, insertbackground=UI_TEXT, width=min(max_len + 6, 60), height=n_lines,
        )
        text_widget.pack(padx=6, pady=6)
        text_widget.insert("1.0", raw_value)
        text_widget.focus()
        text_widget.tag_add("sel", "1.0", "end")

        popup.geometry(f"+{abs_x}+{abs_y}")
        self.edit_popup = popup

        def commit(event=None):
            if self.edit_popup is None:
                return
            new_value = text_widget.get("1.0", "end-1c").strip("\n")
            self.cancel_edit()

            if col_name == "name":
                label["氏名"] = new_value
            else:
                label["住所"] = new_value

            if label["氏名"] or label["住所"]:
                label["_error"] = ""
            else:
                label["_error"] = "宛名・住所ともに空でした"

            status = "OK" if not label["_error"] else f"エラー: {label['_error']}"
            self.tree.set(row_id, "name", label["氏名"].replace("\n", " / "))
            self.tree.set(row_id, "addr", label["住所"].replace("\n", " / "))
            self.tree.set(row_id, "status", status)
            self.tree.item(row_id, tags=("error",) if label["_error"] else ())

            if self.tree.selection() and self.tree.selection()[0] == row_id:
                self.draw_label_preview(label["氏名"], label["住所"])
            return "break"

        def cancel(event=None):
            self.cancel_edit()
            return "break"

        def insert_newline(event=None):
            text_widget.insert("insert", "\n")
            return "break"

        text_widget.bind("<Return>", commit)
        text_widget.bind("<Shift-Return>", insert_newline)
        text_widget.bind("<Escape>", cancel)
        text_widget.bind("<FocusOut>", commit)

    # -------------------- 実寸プレビュー描画 --------------------
    def update_canvas_size(self):
        w_mm = self.settings["label_width_mm"]
        h_mm = self.settings["label_height_mm"]
        max_w, max_h = 320, 220
        scale = min(max_w / w_mm, max_h / h_mm, 4.5)
        scale = max(scale, 1.0)
        self.canvas_w = int(w_mm * scale)
        self.canvas_h = int(h_mm * scale)
        self.canvas.configure(width=self.canvas_w, height=self.canvas_h)

    def draw_placeholder(self):
        self.canvas.delete("all")
        self.canvas.create_rectangle(2, 2, self.canvas_w - 2, self.canvas_h - 2, outline="#cccccc")
        self.canvas.create_text(
            self.canvas_w / 2, self.canvas_h / 2,
            text="一覧から行を選択すると\nここにプレビューが表示されます",
            fill="#999999", justify="center", font=("Yu Gothic UI", 9),
        )

    def draw_label_preview(self, name, addr):
        self.canvas.delete("all")
        self.canvas.create_rectangle(2, 2, self.canvas_w - 2, self.canvas_h - 2, outline="#999999")

        s = self.settings
        # 1pt あたりのピクセル数(実寸イメージ)。セルの内側余白(約5.4pt)も加味する
        px_per_pt = (self.canvas_w / s["label_width_mm"]) * 0.3528
        cell_margin_pt = 5.4
        line_h = 20
        font = ("Yu Gothic UI", 10)

        def place(align, indent_pt):
            ind = float(indent_pt or 0)
            if align == "right":
                return self.canvas_w - (cell_margin_pt + ind) * px_per_pt, "ne"
            if align == "center":
                return self.canvas_w / 2, "n"
            return (cell_margin_pt + ind) * px_per_pt, "nw"

        addr_x, addr_anchor = place(s.get("addr_align", "left"), s.get("addr_indent_pt", 21.0))
        name_x, name_anchor = place(s.get("name_align", "center"), s.get("name_indent_pt", 0.0))

        addr_lines = addr.split("\n") if addr else []
        name_lines = name.split("\n") if name else []
        total_lines = len(addr_lines) + len(name_lines)
        content_h = total_lines * line_h
        y = max(8, (self.canvas_h - content_h) / 2)

        for line in addr_lines:
            self.canvas.create_text(addr_x, y, anchor=addr_anchor, text=line, font=font)
            y += line_h
        for line in name_lines:
            self.canvas.create_text(name_x, y, anchor=name_anchor, text=line, font=font)
            y += line_h

    # -------------------- 用紙設定の説明図(A4縦比率、見切れ・重なり無し) --------------------
    def _draw_settings_diagram(self, canvas):
        """宛名シール用の説明図(A4縦のイメージ)。封筒用の図と同じ大きさ・文字サイズで描く。"""
        canvas.delete("all")
        F = "Yu Gothic UI"

        def label(x, y, **kw):
            # 線と重なっても読めるよう、文字の背面に白地を敷く
            t = canvas.create_text(x, y, **kw)
            bb = canvas.bbox(t)
            if bb:
                bg = canvas.create_rectangle(bb[0] - 2, bb[1], bb[2] + 2, bb[3], fill="white", outline="")
                canvas.tag_lower(bg, t)
            return t

        k = 0.88                       # 1mm = 0.88px(A4縦の比率 210:297 を再現)
        px0, py0 = 66, 36
        px1, py1 = px0 + 210 * k, py0 + 297 * k
        canvas.create_text((px0 + px1) / 2, 14, text="A4用紙(縦向きのイメージ)",
                           font=(F, 10, "bold"), fill="#333333")
        canvas.create_rectangle(px0, py0, px1, py1, outline="#333333", width=2)

        cols_demo, rows_demo = 2, 5
        cell_w, cell_h = 76, 44.5 * k   # 横は左右余白が見えるよう、実寸より少し細く描く
        grid_x0 = px0 + ((px1 - px0) - cell_w * cols_demo) / 2
        grid_y0 = py0 + 23 * k
        grid_x1 = grid_x0 + cell_w * cols_demo
        grid_y1 = grid_y0 + cell_h * rows_demo
        for r in range(rows_demo):
            for c in range(cols_demo):
                x0 = grid_x0 + c * cell_w
                y0 = grid_y0 + r * cell_h
                canvas.create_rectangle(x0, y0, x0 + cell_w, y0 + cell_h, outline="#43a047", width=1)
        canvas.create_text(grid_x0 + 6, grid_y0 + 10, text="(住所)", anchor="w", font=(F, 9), fill="#333333")
        canvas.create_text(grid_x0 + cell_w / 2, grid_y0 + 27, text="(氏名)", font=(F, 9), fill="#333333")

        # 上余白(用紙の左外側に縦矢印)
        ax = px0 - 8
        canvas.create_line(ax, py0, ax, grid_y0, arrow="both", fill="#e53935", width=2)
        label(ax - 4, (py0 + grid_y0) / 2, text="上余白", anchor="e", fill="#e53935", font=(F, 10, "bold"))

        # 1片の幅(上余白の中、1枠目の幅)
        wy = py0 + 11 * k
        canvas.create_line(grid_x0, wy, grid_x0 + cell_w, wy, arrow="both", fill="#fb8c00", width=2)
        label(grid_x0 + cell_w + 8, wy, text="1片の幅", anchor="w", fill="#fb8c00", font=(F, 10, "bold"))

        # 1片の高さ(用紙の右外側、1段目の高さ)
        hx = px1 + 10
        canvas.create_line(hx, grid_y0, hx, grid_y0 + cell_h, arrow="both", fill="#fb8c00", width=2)
        label(hx + 7, grid_y0 + cell_h / 2, text="1片の\n高さ", anchor="w", justify="left",
              fill="#fb8c00", font=(F, 10, "bold"))

        # 縦の面数(行数)(用紙の右外側、全段)
        vy0, vy1 = grid_y0 + cell_h + 12, grid_y1
        canvas.create_line(hx, vy0, hx, vy1, arrow="both", fill="#6d4c41", width=2)
        label(hx + 7, (vy0 + vy1) / 2, text="縦の面数\n(行数)", anchor="w", justify="left",
              fill="#6d4c41", font=(F, 10, "bold"))

        # 下余白(安全マージン)(用紙の下側の余白の中)
        bx = grid_x0 + 14
        canvas.create_line(bx, grid_y1, bx, py1, arrow="both", fill="#e53935", width=2)
        label(bx + 8, (grid_y1 + py1) / 2, text="下余白\n(安全マージン)", anchor="w", justify="left",
              fill="#e53935", font=(F, 10, "bold"))

        # 左右余白(自動計算)(用紙の下に、左右の余白幅を示す)
        ly = py1 + 18
        for gx_a, gx_b in ((px0, grid_x0), (grid_x1, px1)):
            canvas.create_line(gx_a, ly, gx_b, ly, arrow="both", fill="#1e88e5", width=2)
        for gx in (grid_x0, grid_x1):
            canvas.create_line(gx, grid_y1, gx, ly + 4, fill="#90caf9", dash=(3, 3))
        label((px0 + px1) / 2, ly, text="左右余白(自動計算)", fill="#1e88e5", font=(F, 10, "bold"))

        # 横の面数(列数)
        cy = ly + 34
        canvas.create_line(grid_x0, cy, grid_x1, cy, arrow="both", fill="#6d4c41", width=2)
        canvas.create_text((grid_x0 + grid_x1) / 2, cy + 8, text="横の面数(列数)", anchor="n",
                           fill="#6d4c41", font=(F, 10, "bold"))

        canvas.create_text((px0 + px1) / 2 + 20, cy + 52,
                           text="セル内の文字は「フォント名」「文字サイズ」\n欄の指定どおりに表示されます",
                           fill="#8e24aa", font=(F, 9), justify="center")

    def open_paper_settings(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("用紙・レイアウト設定")
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        presets = dict(self.store.get("presets", {}))

        MODE_LABELS = {"label": "宛名シール(グリッド配置)", "envelope": "封筒"}
        MODE_LABELS_REV = {v: k for k, v in MODE_LABELS.items()}

        def preset_names_for_mode(mode):
            builtin_names = BUILTIN_PRESET_ORDER.get(mode, [])
            names = [n for n in builtin_names if n in presets]
            others = sorted(
                n for n in presets
                if n not in builtin_names and presets[n].get("layout_mode", "label") == mode
            )
            return names + others

        # ---- レイアウト種別 ----
        mode_row = ttk.Frame(dlg)
        mode_row.pack(fill="x", padx=10, pady=(10, 0))
        ttk.Label(mode_row, text="レイアウト種別:").pack(side="left")
        mode_var = tk.StringVar(value=MODE_LABELS.get(self.settings.get("layout_mode", "label"), MODE_LABELS["label"]))
        mode_combo = ttk.Combobox(mode_row, textvariable=mode_var, values=list(MODE_LABELS.values()),
                                   state="readonly", width=24)
        mode_combo.pack(side="left", padx=6)

        # 出力様式(Word / PDF)。アプリ共通の設定で、プリセットには含まれない。
        # レイアウト種別の右隣に置き、注意書きはその下に出す
        ttk.Label(mode_row, text="出力様式:").pack(side="left", padx=(16, 0))
        fmt_var = tk.StringVar(value=OUTPUT_FORMAT_LABELS.get(
            self.output_format, OUTPUT_FORMAT_LABELS[DEFAULT_OUTPUT_FORMAT]))
        ttk.Combobox(mode_row, textvariable=fmt_var, values=list(OUTPUT_FORMAT_LABELS.values()),
                     state="readonly", width=14).pack(side="left", padx=6)
        ttk.Label(dlg, text="※出力様式: Wordが入っていないPCでは「PDF」を選びます(出力様式はプリセットには含まれません)",
                  foreground=UI_NOTE).pack(fill="x", padx=10, pady=(2, 0))

        # ---- プリセット行(レイアウト種別ごとに表示するプリセットを分ける) ----
        preset_row = ttk.Frame(dlg)
        preset_row.pack(fill="x", padx=10, pady=(10, 0))
        ttk.Label(preset_row, text="プリセット:").pack(side="left")
        def _find_matching_preset_name(settings):
            """現在の設定(settings)と完全に一致するプリセット名を探す。
            見つからない場合は、そのレイアウト種別の先頭のプリセット名を返す
            (プリセット欄を空欄のままにしないため)。"""
            mode = settings.get("layout_mode", "label")
            candidates = preset_names_for_mode(mode)
            for cand_name in candidates:
                preset = presets.get(cand_name, {})
                if all(settings.get(k) == v for k, v in preset.items()):
                    return cand_name
            return candidates[0] if candidates else ""

        preset_var = tk.StringVar(value=_find_matching_preset_name(self.settings))
        preset_combo = ttk.Combobox(
            preset_row, textvariable=preset_var,
            values=preset_names_for_mode(MODE_LABELS_REV.get(mode_var.get(), "label")),
            state="readonly", width=18,
        )
        preset_combo.pack(side="left", padx=6)

        # ---- 上段: 左に図、右に設定項目(宛名シールモード時のみ表示) ----
        top_frame = ttk.Frame(dlg)

        left_frame = ttk.Frame(top_frame)
        left_frame.pack(side="left", padx=(0, 14))
        diagram = tk.Canvas(left_frame, width=330, height=450, bg="white",
                             highlightthickness=1, highlightbackground="#cccccc")
        diagram.pack()
        self._draw_settings_diagram(diagram)

        right_frame = ttk.Frame(top_frame)
        right_frame.pack(side="left", fill="y")

        fields = {}

        align_vars = {}

        def add_row(parent, r, label_text, key):
            ttk.Label(parent, text=label_text).grid(row=r, column=0, sticky="w", padx=(0, 10), pady=3)
            # 宛名シール用・封筒用の両方に同じ項目を出す場合は、入力値を共有する
            var = fields.get(key) or tk.StringVar(value=str(self.settings.get(key, DEFAULT_SETTINGS.get(key, ""))))
            ttk.Entry(parent, textvariable=var, width=14).grid(row=r, column=1, sticky="w", pady=3)
            fields[key] = var

        def add_align_row(parent, r, label_text, key):
            ttk.Label(parent, text=label_text).grid(row=r, column=0, sticky="w", padx=(0, 10), pady=3)
            var = align_vars.get(key)
            if var is None:
                cur = self.settings.get(key, DEFAULT_SETTINGS[key])
                var = tk.StringVar(value=ALIGN_LABELS.get(cur, ALIGN_LABELS[DEFAULT_SETTINGS[key]]))
                align_vars[key] = var
            ttk.Combobox(parent, textvariable=var, values=list(ALIGN_LABELS.values()),
                         state="readonly", width=11).grid(row=r, column=1, sticky="w", pady=3)

        def font_choices(current):
            try:
                families = {f for f in tkfont.families(dlg) if not f.startswith("@")}
            except Exception:
                families = set()
            head = [f for f in PREFERRED_FONTS if f in families]
            rest = sorted(families - set(head))
            values = head + rest
            if current and current not in values:
                values.insert(0, current)  # 未インストールでも、保存済みのフォント名は選択肢に残す
            return values

        def add_font_row(parent, r, label_text, key):
            ttk.Label(parent, text=label_text).grid(row=r, column=0, sticky="w", padx=(0, 10), pady=3)
            var = fields.get(key)
            if var is None:
                var = tk.StringVar(value=str(self.settings.get(key, DEFAULT_SETTINGS.get(key, ""))))
                fields[key] = var
            ttk.Combobox(parent, textvariable=var, values=font_choices(var.get()),
                         state="readonly", width=22).grid(row=r, column=1, sticky="w", pady=3)

        def make_group(parent, title):
            grp = ttk.LabelFrame(parent, text=title, padding=(10, 6))
            grp.pack(fill="x", pady=(0, 8))
            return grp

        def make_text_group(parent, font_key, size_key):
            """「文字の設定」: フォント(選択式)・文字サイズ・住所/氏名の配置とインデント"""
            grp = make_group(parent, "文字の設定")
            add_font_row(grp, 0, "フォント名:", font_key)
            add_row(grp, 1, "文字サイズ(pt):", size_key)
            add_align_row(grp, 2, "住所の配置:", "addr_align")
            add_row(grp, 3, "住所のインデント(pt):", "addr_indent_pt")
            add_align_row(grp, 4, "氏名の配置:", "name_align")
            add_row(grp, 5, "氏名のインデント(pt):", "name_indent_pt")
            return grp

        # 上から「文字の設定」→「シール設定」の順
        make_text_group(right_frame, "font_name", "font_size_pt")

        grp_seal = make_group(right_frame, "シール設定")
        add_row(grp_seal, 0, "横の面数(列数):", "label_cols")
        add_row(grp_seal, 1, "縦の面数(行数):", "label_rows")
        add_row(grp_seal, 2, "1片の幅(mm):", "label_width_mm")
        add_row(grp_seal, 3, "1片の高さ(mm):", "label_height_mm")
        add_row(grp_seal, 4, "上余白(mm):", "margin_top_mm")
        add_row(grp_seal, 5, "下余白の安全マージン(mm):", "print_safety_mm")

        # ---- 封筒モード用フレーム(左に簡易図、右に設定項目) ----
        envelope_frame = ttk.Frame(dlg)

        env_left = ttk.Frame(envelope_frame)
        env_left.pack(side="left", padx=(10, 14), pady=10)
        env_diagram = tk.Canvas(env_left, width=330, height=480, bg="white",
                                 highlightthickness=1, highlightbackground="#cccccc")
        env_diagram.pack()

        env_right = ttk.Frame(envelope_frame)
        env_right.pack(side="left", fill="y", pady=10)

        # 上から「文字の設定」→「封筒の設定」→「印刷枠設定」の順
        make_text_group(env_right, "envelope_font_name", "envelope_font_size_pt")

        grp_env = make_group(env_right, "封筒の設定")
        add_row(grp_env, 0, "封筒の幅(mm):", "envelope_width_mm")
        add_row(grp_env, 1, "封筒の高さ(mm):", "envelope_height_mm")
        add_row(grp_env, 2, "印刷可能範囲の左マージン(mm):", "envelope_margin_left_mm")
        add_row(grp_env, 3, "印刷可能範囲の右マージン(mm):", "envelope_margin_right_mm")

        grp_frame = make_group(env_right, "印刷枠設定")
        add_row(grp_frame, 0, "住所氏名 印刷枠の幅(mm):", "envelope_content_width_mm")
        add_row(grp_frame, 1, "住所氏名 印刷枠の高さ(mm):", "envelope_content_height_mm")
        add_row(grp_frame, 2, "上辺から印刷枠までの長さ(mm):", "envelope_content_top_mm")

        def draw_envelope_diagram():
            c = env_diagram
            c.delete("all")
            F = "Yu Gothic UI"

            def label(x, y, **kw):
                # 点線と重なっても読めるよう、文字の背面に白地を敷く
                t = c.create_text(x, y, **kw)
                bb = c.bbox(t)
                if bb:
                    bg = c.create_rectangle(bb[0] - 2, bb[1], bb[2] + 2, bb[3], fill="white", outline="")
                    c.tag_lower(bg, t)
                return t

            # 封筒(縦向きの模式図)
            ex0, ey0, ex1, ey1 = 50, 52, 290, 410
            c.create_rectangle(ex0, ey0, ex1, ey1, outline="#333333", width=2)
            c.create_text((ex0 + ex1) / 2, 14, text="封筒(縦向きのイメージ)",
                          font=(F, 10, "bold"), fill="#333333")

            # 印刷可能範囲の左右マージン
            ml = 24
            ay = ey0 - 12
            c.create_line(ex0, ay, ex0 + ml, ay, arrow="both", fill="#1e88e5", width=2)
            c.create_text(ex0 + ml / 2, ay - 3, text="左M", fill="#1e88e5", font=(F, 9, "bold"), anchor="s")
            c.create_line(ex1 - ml, ay, ex1, ay, arrow="both", fill="#1e88e5", width=2)
            c.create_text(ex1 - ml / 2, ay - 3, text="右M", fill="#1e88e5", font=(F, 9, "bold"), anchor="s")
            c.create_line(ex0 + ml, ey0, ex0 + ml, ey1, fill="#90caf9", dash=(3, 3))
            c.create_line(ex1 - ml, ey0, ex1 - ml, ey1, fill="#90caf9", dash=(3, 3))

            # 印刷枠(左右は印刷可能範囲の中央)
            ux0, ux1 = ex0 + ml, ex1 - ml
            fw = (ux1 - ux0) * 0.68
            fx0 = ux0 + ((ux1 - ux0) - fw) / 2
            fx1 = fx0 + fw
            fy0 = ey0 + 130
            fy1 = fy0 + 110
            c.create_rectangle(fx0, fy0, fx1, fy1, outline="#9c27b0", width=2, dash=(4, 3))

            # 枠の中: 上から詰めて印字するイメージ
            cx = (fx0 + fx1) / 2
            c.create_text(fx0 + 8, fy0 + 8, text="〒123-4567", font=(F, 10), anchor="nw", fill="#333333")
            c.create_text(fx0 + 8, fy0 + 28, text="東京都渋谷区…", font=(F, 10), anchor="nw", fill="#333333")
            c.create_text(cx, fy0 + 48, text="山田 太郎 様", font=(F, 10), anchor="n", fill="#333333")
            c.create_text(cx, fy1 - 8, text="↑ 上詰めで印字", font=(F, 9), anchor="s", fill="#999999")

            # 上辺から印刷枠までの長さ
            tx = cx
            c.create_line(tx, ey0, tx, fy0, arrow="both", fill="#e53935", width=2)
            label(tx + 8, (ey0 + fy0) / 2, text="上辺から\n印刷枠まで", fill="#e53935",
                  font=(F, 10, "bold"), anchor="w", justify="left")

            # 印刷枠の幅(枠の下)
            wy = fy1 + 16
            c.create_line(fx0, wy, fx1, wy, arrow="both", fill="#fb8c00", width=2)
            label(cx, wy + 6, text="印刷枠の幅", fill="#fb8c00", font=(F, 10, "bold"), anchor="n")

            # 印刷枠の高さ(枠の右)
            hx = fx1 + 12
            c.create_line(hx, fy0, hx, fy1, arrow="both", fill="#43a047", width=2)
            label(hx + 6, (fy0 + fy1) / 2, text="印刷枠\nの高さ", fill="#43a047",
                  font=(F, 10, "bold"), anchor="w", justify="left")

            c.create_text((ex0 + ex1) / 2, ey1 + 22, text="印刷枠は左右中央に配置されます",
                          fill="#777777", font=(F, 9))
            c.create_text((ex0 + ex1) / 2, ey1 + 40, text="(幅・高さ・上辺からの長さは設定で変更できます)",
                          fill="#777777", font=(F, 9))

        draw_envelope_diagram()

        def apply_mode(*_args):
            mode = MODE_LABELS_REV.get(mode_var.get(), "label")
            preset_combo["values"] = preset_names_for_mode(mode)
            if mode == "envelope":
                top_frame.pack_forget()
                skip_frame.pack_forget()
                envelope_frame.pack(fill="both", expand=True, padx=0, pady=0, before=note)
            else:
                envelope_frame.pack_forget()
                top_frame.pack(fill="both", expand=True, padx=10, pady=10, before=note)
                skip_frame.pack(fill="x", padx=10, pady=(0, 8), before=note)

        def on_mode_selected(*_args):
            mode = MODE_LABELS_REV.get(mode_var.get(), "label")
            candidates = preset_names_for_mode(mode)
            # そのレイアウト種別の先頭プリセットを読み込み、フィールドにも反映する
            # (プリセット欄を空欄のままにしないため)
            if candidates:
                preset_var.set(candidates[0])
                on_load_preset()
            else:
                preset_var.set("")
                apply_mode()

        mode_combo.bind("<<ComboboxSelected>>", on_mode_selected)

        def parse_fields():
            s = {
                "layout_mode": MODE_LABELS_REV.get(mode_var.get(), "label"),
                "label_cols": int(fields["label_cols"].get()),
                "label_rows": int(fields["label_rows"].get()),
                "label_width_mm": float(fields["label_width_mm"].get()),
                "label_height_mm": float(fields["label_height_mm"].get()),
                "margin_top_mm": float(fields["margin_top_mm"].get()),
                "print_safety_mm": float(fields["print_safety_mm"].get()),
                "font_name": fields["font_name"].get().strip() or "游ゴシック",
                "font_size_pt": float(fields["font_size_pt"].get()),
                "addr_align": ALIGN_LABELS_REV.get(align_vars["addr_align"].get(), "left"),
                "addr_indent_pt": float(fields["addr_indent_pt"].get()),
                "name_align": ALIGN_LABELS_REV.get(align_vars["name_align"].get(), "center"),
                "name_indent_pt": float(fields["name_indent_pt"].get()),
                "envelope_width_mm": float(fields["envelope_width_mm"].get()),
                "envelope_height_mm": float(fields["envelope_height_mm"].get()),
                "envelope_margin_left_mm": float(fields["envelope_margin_left_mm"].get()),
                "envelope_margin_right_mm": float(fields["envelope_margin_right_mm"].get()),
                "envelope_content_width_mm": float(fields["envelope_content_width_mm"].get()),
                "envelope_content_height_mm": float(fields["envelope_content_height_mm"].get()),
                "envelope_content_top_mm": float(fields["envelope_content_top_mm"].get()),
                "envelope_font_name": fields["envelope_font_name"].get().strip() or "游ゴシック",
                "envelope_font_size_pt": float(fields["envelope_font_size_pt"].get()),
            }
            if s["label_cols"] <= 0 or s["label_rows"] <= 0:
                raise ValueError
            if s["envelope_width_mm"] <= 0 or s["envelope_height_mm"] <= 0:
                raise ValueError
            if s["envelope_content_width_mm"] <= 0 or s["envelope_content_height_mm"] <= 0:
                raise ValueError
            if s["addr_indent_pt"] < 0 or s["name_indent_pt"] < 0:
                raise ValueError
            if s["envelope_content_top_mm"] < 0:
                raise ValueError
            return s

        def on_load_preset():
            name = preset_var.get()
            if not name or name not in presets:
                return
            p = presets[name]
            for k, var in fields.items():
                if k in p:
                    var.set(str(p[k]))
                elif k in ("addr_indent_pt", "name_indent_pt"):
                    # 配置項目が無い古いプリセットは、既定値(従来どおり)で読み込む
                    var.set(str(DEFAULT_SETTINGS[k]))
                elif k == "envelope_content_top_mm":
                    # 「上辺から印刷枠まで」が無い古いプリセットは、従来の自動配分と同じ位置にする
                    var.set(str(legacy_envelope_top_mm(dict(DEFAULT_SETTINGS, **p))))
            for k, var in align_vars.items():
                var.set(ALIGN_LABELS.get(p.get(k, DEFAULT_SETTINGS[k]), ALIGN_LABELS[DEFAULT_SETTINGS[k]]))
            if "layout_mode" in p:
                mode_var.set(MODE_LABELS.get(p["layout_mode"], MODE_LABELS["label"]))
            apply_mode()

        def on_save_preset():
            try:
                parsed = parse_fields()
            except ValueError:
                messagebox.showerror("エラー", "保存する前に数値の入力を確認してください。", parent=dlg)
                return
            name = simpledialog.askstring("プリセット名", "このプリセットの名前を入力してください:", parent=dlg)
            if not name:
                return
            presets[name] = parsed
            self.store["presets"] = presets
            try:
                save_store(self.store)
            except Exception as e:
                self.log_write(f"[注意] プリセットの保存に失敗しました: {e}")
                return
            preset_combo["values"] = preset_names_for_mode(parsed["layout_mode"])
            preset_var.set(name)
            self.log_write(f"プリセット「{name}」を保存しました。")

        def on_delete_preset():
            name = preset_var.get()
            if not name or name not in presets:
                return
            if not messagebox.askyesno("確認", f"プリセット「{name}」を削除しますか?", parent=dlg):
                return
            del presets[name]
            self.store["presets"] = presets
            try:
                save_store(self.store)
            except Exception as e:
                self.log_write(f"[注意] プリセットの削除に失敗しました: {e}")
            preset_combo["values"] = preset_names_for_mode(MODE_LABELS_REV.get(mode_var.get(), "label"))
            preset_var.set("")
            self.log_write(f"プリセット「{name}」を削除しました。")

        ttk.Button(preset_row, text="名前を付けて保存", command=on_save_preset).pack(side="left", padx=2)
        ttk.Button(preset_row, text="削除", command=on_delete_preset).pack(side="left", padx=2)

        preset_combo.bind("<<ComboboxSelected>>", lambda *_a: on_load_preset())

        # ---- 印刷する枠の指定(スキップしたい枠をクリック・宛名シールモード時のみ表示) ----
        skip_frame = ttk.LabelFrame(dlg, text="印刷する枠の指定(グレーの枠は1枚目だけ印刷をスキップします)")
        skip_inner = ttk.Frame(skip_frame)
        skip_inner.pack(fill="x", padx=8, pady=6)
        skip_canvas = tk.Canvas(skip_inner, bg="white", highlightthickness=1,
                                 highlightbackground="#cccccc")
        skip_canvas.pack(side="left")
        skip_canvas.grid_cols = None
        skip_canvas.grid_rows = None

        def get_grid_dims():
            try:
                c = int(fields["label_cols"].get())
                r = int(fields["label_rows"].get())
                if c <= 0 or r <= 0:
                    return None
                return c, r
            except (ValueError, KeyError):
                return None

        def redraw_skip_grid(*_args):
            dims = get_grid_dims()
            if dims is None:
                return
            cols, rows = dims
            self.skip_slots = {i for i in self.skip_slots if i < cols * rows}

            cell_w, cell_h = 40, 28
            pad = 2
            skip_canvas.configure(width=cols * cell_w + pad * 2, height=rows * cell_h + pad * 2)
            skip_canvas.delete("all")

            for r in range(rows):
                for c in range(cols):
                    idx = r * cols + c
                    x0 = pad + c * cell_w
                    y0 = pad + r * cell_h
                    x1 = x0 + cell_w - 2
                    y1 = y0 + cell_h - 2
                    skipped = idx in self.skip_slots
                    fill = "#e0e0e0" if skipped else "#e8f5e9"
                    outline = "#9e9e9e" if skipped else "#4caf50"
                    skip_canvas.create_rectangle(x0, y0, x1, y1, fill=fill, outline=outline, width=2)
                    text = "スキップ" if skipped else str(idx + 1)
                    text_fill = "#757575" if skipped else "#1b5e20"
                    skip_canvas.create_text(
                        (x0 + x1) / 2, (y0 + y1) / 2, text=text,
                        font=("Yu Gothic UI", 8), fill=text_fill,
                    )

            skip_canvas.grid_cols = cols
            skip_canvas.grid_rows = rows
            skip_canvas.cell_w = cell_w
            skip_canvas.cell_h = cell_h
            skip_canvas.pad = pad

        def on_skip_click(event):
            cols = skip_canvas.grid_cols
            rows = skip_canvas.grid_rows
            if cols is None or rows is None:
                return
            c = int((event.x - skip_canvas.pad) // skip_canvas.cell_w)
            r = int((event.y - skip_canvas.pad) // skip_canvas.cell_h)
            if 0 <= c < cols and 0 <= r < rows:
                idx = r * cols + c
                if idx in self.skip_slots:
                    self.skip_slots.discard(idx)
                else:
                    self.skip_slots.add(idx)
                redraw_skip_grid()

        def clear_skip():
            if not self.skip_slots:
                return
            self.skip_slots = set()
            redraw_skip_grid()

        skip_canvas.bind("<Button-1>", on_skip_click)
        fields["label_cols"].trace_add("write", redraw_skip_grid)
        fields["label_rows"].trace_add("write", redraw_skip_grid)
        redraw_skip_grid()

        ttk.Button(skip_inner, text="全部使う(スキップ解除)", command=clear_skip).pack(side="left", padx=10)
        ttk.Label(
            skip_inner,
            text="枠をクリックするたびに「使用/スキップ」が切り替わります。\n"
                 "(例:シールが既に使われている左上だけ飛ばして続きから印刷、など)\n"
                 "※スキップは1枚目のみ有効です。",
            foreground=UI_NOTE, justify="left",
        ).pack(side="left", padx=6)

        note = ttk.Label(
            dlg,
            text="※A4縦(210×297mm)を前提に、左右余白は自動計算されます。\n"
                 "「OK(保存)」を押すと現在の内容が既定設定として保存され、次回起動時にも使われます。",
            foreground=UI_NOTE, justify="left",
        )
        note.pack(fill="x", padx=10, pady=(0, 8))

        btn_frame = ttk.Frame(dlg)
        btn_frame.pack(pady=(0, 12))

        def on_ok():
            try:
                new_settings = parse_fields()
            except ValueError:
                messagebox.showerror("エラー", "数値の入力に誤りがあります。", parent=dlg)
                return

            self.settings = new_settings
            self.store["current"] = new_settings
            self.store["presets"] = presets
            # 出力様式(アプリ共通の設定。変わったときは出力ファイル欄の拡張子も替える)
            self.set_output_format(OUTPUT_FORMAT_LABELS_REV.get(fmt_var.get(), self.output_format))
            try:
                save_store(self.store)
            except Exception as e:
                self.log_write(f"[注意] 設定の保存に失敗しました: {e}")
            else:
                self.log_write(f"設定を保存しました: {get_settings_path()}")

            self.update_canvas_size()
            sel = self.tree.selection()
            if sel and sel[0] in self.row_to_ref:
                rec, label_key = self.row_to_ref[sel[0]]
                label = rec[label_key]
                self.draw_label_preview(label["氏名"], label["住所"])
            else:
                self.draw_placeholder()
            dlg.destroy()

        ttk.Button(btn_frame, text="OK(保存)", command=on_ok).pack(side="left", padx=6)
        ttk.Button(btn_frame, text="キャンセル", command=dlg.destroy).pack(side="left", padx=6)

        apply_mode()

    # -------------------- 出力 --------------------
    def browse_output(self):
        ext = OUTPUT_FORMAT_EXT[self.output_format]
        type_name = "PDFファイル" if self.output_format == "pdf" else "Wordファイル"
        f = filedialog.asksaveasfilename(
            initialdir=os.path.dirname(self.out_var.get() or "."),
            initialfile=os.path.basename(self.out_var.get() or (DEFAULT_OUTPUT_BASENAME + ext)),
            defaultextension=ext,
            filetypes=[(type_name, "*" + ext)],
        )
        if f:
            self.out_var.set(f)

    def log_write(self, text):
        def _write():
            self.log.configure(state="normal")
            self.log.insert("end", text + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
        self.root.after(0, _write)

    def run_clicked(self):
        self.cancel_edit()
        if not self.records:
            messagebox.showwarning("確認", "対象ファイルがありません。ファイルを読み込んでください。")
            return
        out_path = self.out_var.get().strip()
        if not out_path:
            messagebox.showerror("エラー", "出力ファイルを指定してください。")
            return

        self.run_btn.set_enabled(False)
        self.busy += 1
        thread = threading.Thread(target=self._build, args=(out_path,), daemon=True)
        thread.start()

    def _build(self, out_path):
        try:
            fmt = self.output_format
            ext = OUTPUT_FORMAT_EXT[fmt]
            # 出力ファイル欄の拡張子が出力様式と違うときは、様式に合わせて直す
            base, cur_ext = os.path.splitext(out_path)
            if cur_ext.lower() != ext:
                out_path = base + ext
                self.log_write(f"[注意] 出力様式に合わせて、出力ファイルの拡張子を「{ext}」にしました。")
            out_file = get_unique_output_path(out_path)
            if out_file != out_path:
                self.log_write(f"[注意] 「{out_path}」は既に存在するため、代わりに「{out_file}」として出力します。")

            font_fallback = None
            if self.settings.get("layout_mode", "label") == "envelope":
                if fmt == "pdf":
                    result = build_envelope_pdf(self.records, out_file, self.settings,
                                                slot_mode=self.slot_mode)
                    font_fallback = result.get("font_fallback")
                else:
                    result = build_envelope_document(self.records, out_file, self.settings,
                                                     slot_mode=self.slot_mode)
                printed = result["printed"]
                total = result["total"]
                if result["no_postal"]:
                    self.log_write(
                        "[注意] 郵便番号を抽出できなかったデータがあります(該当箇所は空欄で出力): "
                        + ", ".join(result["no_postal"])
                    )
                self.log_write(f"完了: {printed}/{total}件の郵便番号を印字し、{out_file} に出力しました。")
                done_msg = f"{printed}/{total}件の郵便番号を印字しました。\nファイルを開きます。"
            else:
                if fmt == "pdf":
                    result = build_label_pdf(self.records, out_file, self.settings,
                                             skip_slots=self.skip_slots, slot_mode=self.slot_mode)
                    font_fallback = result.get("font_fallback")
                else:
                    build_label_document(self.records, out_file, self.settings,
                                         skip_slots=self.skip_slots, slot_mode=self.slot_mode)
                active = [lb for _r, _k, lb in iter_active_labels(self.records, self.slot_mode)]
                total_slots = len(active)
                ok_slots = sum(1 for lb in active if not lb["_error"])
                self.log_write(f"完了: {ok_slots}/{total_slots}枠を {out_file} に出力しました。")
                done_msg = f"{ok_slots}/{total_slots}枠を出力しました。\nファイルを開きます。"

            if font_fallback:
                self.log_write(
                    f"[注意] フォント「{font_fallback}」がこのPCで見つからない(または読み込めない)ため、"
                    "代替のフォントでPDFを出力しました。PDFを開いたPCの日本語フォントで表示されます。")
            if fmt == "pdf":
                done_msg += "\n(PDFは「拡大/縮小なし(実際のサイズ)」で印刷してください)"

            def _done():
                self.busy -= 1
                self.run_btn.set_enabled(True)
                messagebox.showinfo("完了", done_msg)
                self.open_file(out_file)
            self.root.after(0, _done)

        except Exception as e:
            # lambdaは後から実行されるが、except節を出ると変数 e は消えるため、文字列にして渡す
            err_text = str(e)
            self.log_write(f"[エラー] 処理中に問題が発生しました: {err_text}")

            def _failed():
                self.busy -= 1
                self.run_btn.set_enabled(True)
                messagebox.showerror("エラー", f"処理中に問題が発生しました:\n{err_text}")
            self.root.after(0, _failed)

    def open_file(self, path):
        try:
            if platform.system() == "Windows":
                os.startfile(path)  # noqa
            elif platform.system() == "Darwin":
                subprocess.run(["open", path])
            else:
                subprocess.run(["xdg-open", path])
        except Exception as e:
            self.log_write(f"[注意] ファイルの自動オープンに失敗しました: {e}")


# 「使い方」の説明画像(Base64)は usage_images.py にあります。

# 「使い方」の■見出し(先頭一致)ごとに表示する画像の名前(表示順)
USAGE_SECTION_IMAGES = {
    "基本の流れ": ["main_overview"],
    "ボタンの説明": ["buttons"],
    "一覧表示の見方と修正": ["list_view", "slot_menu", "slot_modes", "ctx_menu", "blank_add"],
    "氏名・住所の配置とインデント": ["align_dialog", "align_samples"],
    "用紙設定の画面の見方": ["paper_label", "paper_env"],
    "用紙設定プリセットの作り方": ["preset_steps"],
    "受注業務連絡票": ["oz_rule"],
}


def load_usage_photo(master, key):
    """説明画像を読み込む。help_images フォルダの同名PNGを優先し、無ければ埋め込み画像を使う。"""
    try:
        path = os.path.join(BASE_DIR, "help_images", key + ".png")
        if os.path.isfile(path):
            return tk.PhotoImage(master=master, file=path)
    except Exception:
        pass
    try:
        data = "".join(USAGE_IMAGES.get(key, "").split())
        if data:
            return tk.PhotoImage(master=master, data=data)
    except Exception:
        pass
    return None


def main():
    global DND_AVAILABLE
    root = None
    if DND_AVAILABLE:
        try:
            root = TkinterDnD.Tk()
        except Exception as e:
            # exe化環境などで tkdnd ネイティブライブラリの読み込みに失敗した場合、
            # ドラッグ&ドロップ機能なしの通常ウィンドウとして起動を続ける
            # (ここで諦めてクラッシュするより、ボタンからの追加だけでも使える方が良いため)
            print(f"[注意] ドラッグ&ドロップ機能を初期化できませんでした: {e}")
            DND_AVAILABLE = False
    if root is None:
        root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
