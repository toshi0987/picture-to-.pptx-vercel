import os
from flask import Flask, request, send_file, render_template_string, render_template, redirect
from pptx import Presentation
from pptx.util import Inches, Emu
from PIL import Image
from io import BytesIO
from datetime import datetime
import tempfile
# HEICファイル対応のためのライブラリをインポート
import pillow_heif
# Image.open()でHEICファイルを扱えるように登録
try:
    pillow_heif.register_heif_opener()
except Exception as e:
    # 環境によっては登録時にエラーが出ることがあるため、エラーを無視して続行
    print(f"HEIF opener registration failed (may be harmless): {e}")
# Flaskアプリケーションの初期化
app = Flask(__name__)
# スライドの標準サイズ (ワイドスクリーン 16:9, 10インチ x 5.625インチ)
SLIDE_WIDTH_INCHES = 10
SLIDE_HEIGHT_INCHES = 5.625
SLIDE_WIDTH_EMU = Inches(SLIDE_WIDTH_INCHES).emu
SLIDE_HEIGHT_EMU = Inches(SLIDE_HEIGHT_INCHES).emu
# 対応可能な画像拡張子のリスト (HEIC/HEIFを含め、Pillowで読み込める形式を想定)
ALLOWED_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.heic', '.heif', '.webp')
@app.route('/', methods=['GET', 'POST'])
def upload_file():
    """
    ファイルアップロードとPPtx生成を処理するルート。
    """
    if request.method == 'POST':
        if 'photos' not in request.files:
            return "ファイルがアップロードされていません。", 400
        files = request.files.getlist('photos')
        # 許容された拡張子を持つファイルのみをフィルタリング
        image_files = [
            f for f in files
            if f.filename.lower().endswith(ALLOWED_EXTENSIONS)
        ]
        if not image_files:
            # ユーザーにどの形式が許可されているか表示
            return f"有効な画像ファイルが見つかりませんでした。 ({', '.join(ALLOWED_EXTENSIONS)}など対応)", 400
        # Presentationオブジェクトを初期化（ワイドスクリーン 16:9）
        prs = Presentation()
        prs.slide_width = SLIDE_WIDTH_EMU
        prs.slide_height = SLIDE_HEIGHT_EMU
        # レイアウト: 空のレイアウトを選択
        blank_slide_layout = prs.slide_layouts[6]
        try:
            forloop=0
            for file in image_files:
                forloop=forloop+1
                print("forloop:"+str(forloop))
                # 1. 画像ファイルを読み込み、Pillow Imageオブジェクトにする
                original_filename = file.filename
                print(str(original_filename))
                print("error_check:0111")
                original_stream = BytesIO(file.read())
                print("error_check:0112")
                img = Image.open(original_stream)
                print("error_check:0113")
                # 2. すべての画像ファイルをJPEGに変換する
                processed_stream = BytesIO()
                print("error_check:0114")
                # JPEGとして保存するために'RGB'モードに変換する (RGBAやPなどのモードを処理)
                if img.mode in ('RGBA', 'P', 'LA', 'CMYK'):
                    print("error_check:0115")
                    # 透過度情報(アルファチャンネル)はJPEGでは失われる
                    img = img.convert('RGB')
                    print("error_check:0116")
                # インメモリのストリームにJPEG形式で保存
                img.save(processed_stream, format='jpeg')
                print("error_check:0117")
                processed_stream.seek(0) # ポインタを先頭に戻す
                print("error_check:0118")
                # 3. 変換後の画像ストリームからサイズ情報を取得
                # (imgオブジェクトのサイズは変わらないが、新しいストリームを使用するため、imgオブジェクトをそのまま再利用)
                img_width_px, img_height_px = img.size
                print("error_check:0119")
                # 4. 新しいスライドを追加
                slide = prs.slides.add_slide(blank_slide_layout)
                print("error_check:0120")
                # 5. 画像をスライド内に収まるように縮小する比率を計算 (Contain/Fit)
                scale_w = SLIDE_WIDTH_EMU / img_width_px
                print("error_check:0121")
                scale_h = SLIDE_HEIGHT_EMU / img_height_px
                print("error_check:0122")
                # フィット（Contain）のために小さいスケールファクターを採用
                scale_factor = min(scale_w, scale_h)
                print("error_check:0123")
                # 6. スライドに配置する新しいサイズと中央配置のオフセットを計算
                pic_width_emu = int(img_width_px * scale_factor)
                print("error_check:0124")
                pic_height_emu = int(img_height_px * scale_factor)
                print("error_check:0125")
                left_offset = (SLIDE_WIDTH_EMU - pic_width_emu) // 2
                print("error_check:0126")
                top_offset = (SLIDE_HEIGHT_EMU - pic_height_emu) // 2
                print("error_check:0127")
                # 7. JPEG形式に変換された画像ストリームをスライドに挿入
                print("error_check:0128")
                picture = slide.shapes.add_picture(
                    processed_stream,
                    left=left_offset,
                    top=top_offset,
                    width=pic_width_emu,
                    height=pic_height_emu
                )
                print("error_check:0129")
            # 一時ファイルにPPtxを保存
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            print("error_check:4111")
            pptx_filename = f"Generated_Presentation_{timestamp}.pptx"
            print("error_check:4112")
            with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
                print("error_check:4113")
                temp_pptx_path = tmp.name
                print("error_check:4114")
                prs.save(temp_pptx_path)
                print("error_check:4115")
            # ファイルをクライアントに送信
            return send_file(
                temp_pptx_path,
                mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
                as_attachment=True,
                download_name=pptx_filename
            )
            print("error_check:4116")
        except Exception as e:
            # エラー処理
            print(f"Error occurred: {e}")
            return f"/.pptxファイルの生成中にエラーが発生しました: {e}", 500
    # GETリクエストの場合、アップロードフォームを表示
    
    return render_template("index.html")
# 開発用サーバーの起動
if __name__ == '__main__':
    app.run(debug=False)