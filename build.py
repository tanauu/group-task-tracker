"""雛形のExcelを作り直す。

使い方:  python build.py            → dist/ に4ファイルを作る
         python build.py --release  → templates/ を作り直した内容で上書きする
"""
import os, re, sys, zipfile
import openpyxl

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(ROOT, "src"))
from translate import to_english

JA = re.compile("[\u3000-\u30ff\u4e00-\u9fff\uff00-\uffef]")
TARGETS = [  # ファイル名, 英語版か, サンプル入りか
    ("グループ業務管理表.xlsx", False, False),
    ("グループ業務管理表_サンプル入り.xlsx", False, True),
    ("Group_Task_Tracker.xlsx", True, False),
    ("Group_Task_Tracker_Sample.xlsx", True, True),
]


def check_colors(path):
    """条件付き書式の塗り色がExcelで表示される書き方（bgColor）になっているか確かめる。"""
    dxfs = re.search("<dxfs.*?</dxfs>", zipfile.ZipFile(path).read("xl/styles.xml").decode("utf-8"), re.S)[0]
    bad = [f for f in re.findall("<fill>.*?</fill>", dxfs, re.S) if "<bgColor rgb=" not in f]
    if bad:
        sys.exit(f"{os.path.basename(path)}: Excelで表示されない塗り色があります: {bad[:3]}")


def main():
    out = os.path.join(ROOT, "templates" if "--release" in sys.argv else "dist")
    os.makedirs(out, exist_ok=True)
    ja = open(os.path.join(ROOT, "src", "tracker_ja.py"), encoding="utf-8").read()
    for name, english, sample in TARGETS:
        path = os.path.join(out, name)
        os.environ["TRACKER_SAMPLE"] = "1" if sample else "0"
        os.environ["TRACKER_OUT"] = path
        exec(compile(to_english(ja) if english else ja, name, "exec"), {"__name__": "tracker"})
        if english:
            left = [f"{w.title}!{c.coordinate}" for w in openpyxl.load_workbook(path) for r in w for c in r
                    if isinstance(c.value, str) and JA.search(c.value)]
            if left:
                sys.exit(f"英語版に日本語が残っています。translations_en.json に訳を追加してください: {left[:10]}")
        check_colors(path)
        print("作成:", os.path.relpath(path, ROOT))


if __name__ == "__main__":
    main()
