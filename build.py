"""BookAutoSystem ビルドスクリプト

PyInstaller でビルドし、config・data・Playwrightブラウザを
出力フォルダにコピーする。

使い方:
  python build.py
"""

import os
import sys
import shutil
import subprocess

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
DIST_DIR = os.path.join(ROOT_DIR, "dist", "BookAutoSystem")

# Windows端末のエンコード問題を回避
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def step(msg):
    print(f"\n{'='*60}")
    print(f"  {msg}")
    print(f"{'='*60}")


def main():
    step("1. PyInstaller ビルド実行")
    result = subprocess.run(
        [sys.executable, "-m", "PyInstaller", "bookautosystem.spec", "--noconfirm"],
        cwd=ROOT_DIR,
    )
    if result.returncode != 0:
        print("ERROR: PyInstaller ビルド失敗")
        sys.exit(1)

    step("2. config/ フォルダをコピー")
    src_config = os.path.join(ROOT_DIR, "config")
    dst_config = os.path.join(DIST_DIR, "config")
    if os.path.exists(dst_config):
        shutil.rmtree(dst_config)
    shutil.copytree(src_config, dst_config)
    print(f"  → {dst_config}")

    step("3. data/ フォルダ構成を作成")
    for subdir in ["db", "screenshots", "html_snapshots", "csv", "output"]:
        path = os.path.join(DIST_DIR, "data", subdir)
        os.makedirs(path, exist_ok=True)
        print(f"  → {path}")

    # 自家在庫ファイル / URL指定型ファイルのサンプルをコピー
    for fname in ("self_stock.xlsx", "self_stock.csv",
                  "url_specified.xlsx", "url_specified.tsv"):
        src = os.path.join(ROOT_DIR, "data", "csv", fname)
        if os.path.exists(src):
            shutil.copy2(src, os.path.join(DIST_DIR, "data", "csv", fname))
            print(f"  → {fname} コピー")

    step("4. logs/ フォルダを作成")
    os.makedirs(os.path.join(DIST_DIR, "logs"), exist_ok=True)

    step("5. Playwright ブラウザをコピー")
    pw_src = os.path.join(os.environ.get("LOCALAPPDATA", ""), "ms-playwright")
    pw_dst = os.path.join(DIST_DIR, "playwright-browsers")

    if os.path.exists(pw_src):
        if os.path.exists(pw_dst):
            shutil.rmtree(pw_dst)
        print(f"  コピー中... (これには数分かかることがあります)")
        shutil.copytree(pw_src, pw_dst)
        # サイズ確認
        total_size = sum(
            os.path.getsize(os.path.join(dp, f))
            for dp, _, fns in os.walk(pw_dst)
            for f in fns
        )
        print(f"  → {pw_dst} ({total_size // (1024*1024)} MB)")
    else:
        print(f"  WARNING: Playwright ブラウザが見つかりません: {pw_src}")
        print(f"  実行前に playwright install chromium を実行してください")

    step("6. launcher.py をコピー")
    launcher_src = os.path.join(ROOT_DIR, "launcher.py")
    if os.path.exists(launcher_src):
        shutil.copy2(launcher_src, os.path.join(DIST_DIR, "launcher.py"))

    step("ビルド完了")
    print(f"""
  出力先: {DIST_DIR}

  実行方法:
    cd dist\\BookAutoSystem
    BookAutoSystem.exe --once     (1回実行)
    BookAutoSystem.exe --web      (管理画面のみ)
    BookAutoSystem.exe            (常駐モード)

  配布方法:
    dist\\BookAutoSystem フォルダをZIP圧縮して配布
    受取側はフォルダを展開して BookAutoSystem.exe を実行するだけ
""")


if __name__ == "__main__":
    main()
