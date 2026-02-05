"""
Flask Web 應用程式
報品格式轉換系統 - 支援多出版社、多通路
"""
from flask import Flask, render_template, request, send_file, jsonify
from flask_cors import CORS
from werkzeug.utils import secure_filename
import os
import uuid
from datetime import datetime

from config_manager import ConfigManager
from parsers.base_parser import ParserFactory, HTMLWordParser
from generators.base_generator import GeneratorFactory

app = Flask(__name__)
CORS(app)

# 設定
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
ALLOWED_EXTENSIONS = {'xls', 'xlsx', 'doc', 'docx'}

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB

# 確保資料夾存在
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# 初始化配置管理器
config_manager = ConfigManager()


def allowed_file(filename):
    """檢查檔案類型是否允許"""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route('/')
def index():
    """首頁"""
    return render_template('index.html')


@app.route('/api/publishers', methods=['GET'])
def get_publishers():
    """
    獲取出版社列表 API
    """
    try:
        publishers = config_manager.get_publisher_list()
        return jsonify({
            'success': True,
            'publishers': publishers
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/channels', methods=['GET'])
def get_channels():
    """
    獲取通路列表 API
    """
    try:
        channels = config_manager.get_channel_list()
        return jsonify({
            'success': True,
            'channels': channels
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/upload', methods=['POST'])
def upload_files():
    """
    上傳檔案 API
    接收出版社的檔案和選擇的出版社/通路
    """
    try:
        # 獲取出版社和通路選擇
        publisher_code = request.form.get('publisher')
        channel_code = request.form.get('channel')
        
        if not publisher_code:
            return jsonify({'error': '請選擇出版社'}), 400
        
        if not channel_code:
            return jsonify({'error': '請選擇通路'}), 400
        
        # 驗證出版社和通路是否存在
        publisher_config = config_manager.get_publisher(publisher_code)
        channel_config = config_manager.get_channel(channel_code)
        
        if not publisher_config:
            return jsonify({'error': f'出版社 {publisher_code} 不存在'}), 400
        
        if not channel_config:
            return jsonify({'error': f'通路 {channel_code} 不存在'}), 400
        
        # 根據出版社配置檢查所需檔案
        requires_excel = publisher_config.get('requires_excel', False)
        requires_word = publisher_config.get('requires_word', True)
        
        excel_file = request.files.get('excel_file')
        word_file = request.files.get('word_file')
        
        # 檢查必要的檔案
        if requires_excel and (not excel_file or excel_file.filename == ''):
            return jsonify({'error': '請上傳 Excel 檔案'}), 400
        
        if requires_word and (not word_file or word_file.filename == ''):
            return jsonify({'error': '請上傳 Word 檔案'}), 400
        
        # 驗證檔案格式
        if excel_file and excel_file.filename != '' and not allowed_file(excel_file.filename):
            return jsonify({'error': 'Excel 檔案格式不支援'}), 400
        
        if word_file and word_file.filename != '' and not allowed_file(word_file.filename):
            return jsonify({'error': 'Word 檔案格式不支援'}), 400
        
        # 生成唯一的任務 ID
        task_id = str(uuid.uuid4())
        task_folder = os.path.join(app.config['UPLOAD_FOLDER'], task_id)
        os.makedirs(task_folder, exist_ok=True)
        
        # 儲存檔案
        excel_path = None
        if excel_file and excel_file.filename != '':
            # 保留副檔名
            original_ext = excel_file.filename.rsplit('.', 1)[1] if '.' in excel_file.filename else ''
            safe_name = secure_filename(excel_file.filename)
            # 如果secure_filename移除了副檔名，重新加上
            if original_ext and '.' not in safe_name:
                safe_name = f"{safe_name}.{original_ext}"
            excel_path = os.path.join(task_folder, safe_name)
            excel_file.save(excel_path)
        
        word_path = None
        if word_file and word_file.filename != '':
            # 保留副檔名
            original_ext = word_file.filename.rsplit('.', 1)[1] if '.' in word_file.filename else ''
            safe_name = secure_filename(word_file.filename)
            # 如果secure_filename移除了副檔名，重新加上
            if original_ext and '.' not in safe_name:
                safe_name = f"{safe_name}.{original_ext}"
            word_path = os.path.join(task_folder, safe_name)
            word_file.save(word_path)
        
        return jsonify({
            'success': True,
            'task_id': task_id,
            'publisher': publisher_code,
            'channel': channel_code,
            'excel_path': excel_path,
            'word_path': word_path,
            'message': '檔案上傳成功'
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/parse/<task_id>', methods=['GET'])
def parse_files(task_id):
    """
    解析檔案 API
    根據選擇的出版社動態解析檔案
    """
    try:
        # 獲取參數
        publisher_code = request.args.get('publisher')
        
        if not publisher_code:
            return jsonify({'error': '缺少出版社參數'}), 400
        
        publisher_config = config_manager.get_publisher(publisher_code)
        if not publisher_config:
            return jsonify({'error': f'出版社 {publisher_code} 不存在'}), 400
        
        task_folder = os.path.join(app.config['UPLOAD_FOLDER'], task_id)
        
        if not os.path.exists(task_folder):
            return jsonify({'error': '找不到上傳的檔案'}), 404
        
        # 找出上傳的檔案
        files = os.listdir(task_folder)
        excel_file = None
        word_file = None
        
        for filename in files:
            if '.' not in filename:
                continue
            ext = filename.rsplit('.', 1)[1].lower()
            if ext in ['xls', 'xlsx']:
                excel_file = os.path.join(task_folder, filename)
            elif ext in ['doc', 'docx']:
                word_file = os.path.join(task_folder, filename)
        
        # 根據出版社配置檢查必要檔案
        if publisher_config.get('requires_excel', False) and not excel_file:
            return jsonify({'error': '找不到 Excel 檔案'}), 404
        
        if publisher_config.get('requires_word', True) and not word_file:
            return jsonify({'error': '找不到 Word 檔案'}), 404
        
        # 使用動態解析器
        parser = ParserFactory.create_parser(publisher_config)
        
        # 根據 file_format 決定是否需要解析 Excel
        if parser:
            book_data = parser.parse(excel_file)
        else:
            # 如果只有 Word 檔案（如悅知、千魚等），直接初始化空資料
            book_data = {}
        
        # 如果有 Word 檔案，使用對應的 Word 解析器
        if word_file:
            word_parser = ParserFactory.create_word_parser(publisher_config)
            word_data = word_parser.parse(word_file)
            book_data.update(word_data)
        
        return jsonify({
            'success': True,
            'data': book_data,
            'publisher': publisher_code,
            'message': '檔案解析成功'
        })
        
    except Exception as e:
        import traceback
        return jsonify({
            'error': str(e),
            'traceback': traceback.format_exc()
        }), 500


@app.route('/api/convert/<task_id>', methods=['POST'])
def convert_to_channel(task_id):
    """
    轉換格式 API
    根據選擇的通路動態轉換格式
    """
    try:
        # 獲取資料和參數
        request_data = request.json
        book_data = request_data.get('data', {})
        channel_code = request_data.get('channel')
        
        if not channel_code:
            return jsonify({'error': '缺少通路參數'}), 400
        
        if not book_data:
            return jsonify({'error': '沒有資料可以轉換'}), 400
        
        channel_config = config_manager.get_channel(channel_code)
        if not channel_config:
            return jsonify({'error': f'通路 {channel_code} 不存在'}), 400
        
        # 使用動態生成器
        generator = GeneratorFactory.create_generator(channel_config)
        
        # 生成輸出檔案
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        book_name = book_data.get('book_title', 'output')[:20]  # 限制檔名長度
        channel_name = channel_config.get('name', channel_code)
        output_filename = f"{book_name}_{channel_name}_{timestamp}.xlsx"
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], task_id + '_' + output_filename)
        
        # 生成檔案
        success = generator.generate(book_data, output_path)
        
        if not success:
            return jsonify({'error': '生成 Excel 檔案失敗'}), 500
        
        return jsonify({
            'success': True,
            'output_filename': task_id + '_' + output_filename,
            'download_url': f'/api/download/{task_id + "_" + output_filename}',
            'channel': channel_code,
            'message': f'成功轉換為{channel_name}格式'
        })
        
    except Exception as e:
        import traceback
        return jsonify({
            'error': str(e),
            'traceback': traceback.format_exc()
        }), 500


@app.route('/api/download/<filename>', methods=['GET'])
def download_file(filename):
    """
    下載檔案 API
    下載生成的金石堂格式 Excel 檔案
    """
    try:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        
        if not os.path.exists(file_path):
            return jsonify({'error': '檔案不存在'}), 404
        
        return send_file(
            file_path,
            as_attachment=True,
            download_name=filename.split('_', 1)[1] if '_' in filename else filename
        )
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/health', methods=['GET'])
def health_check():
    """健康檢查"""
    return jsonify({
        'status': 'ok',
        'service': '報品格式轉換系統',
        'version': '1.0.0'
    })


if __name__ == '__main__':
    print("=" * 80)
    print("報品格式轉換系統 - 支援多出版社、多通路")
    print("=" * 80)
    print("系統啟動中...")
    print(f"上傳資料夾: {UPLOAD_FOLDER}")
    print(f"輸出資料夾: {OUTPUT_FOLDER}")
    
    # 顯示可用的出版社
    print("\n可用的出版社：")
    for pub in config_manager.get_publisher_list():
        print(f"  - {pub['name']} ({pub['code']})")
    
    # 顯示可用的通路
    print("\n可用的通路：")
    for ch in config_manager.get_channel_list():
        status = "✓" if ch['available'] else "✗ 範本缺失"
        print(f"  - {ch['name']} ({ch['code']}) {status}")
    
    print("\n請在瀏覽器開啟: http://localhost:5000")
    print("=" * 80)
    
    app.run(debug=True, host='0.0.0.0', port=5000)
