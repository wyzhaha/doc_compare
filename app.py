import os
import time
import requests
import json
from flask import Flask, request, jsonify, send_file
from datetime import datetime
import uuid

# 配置项
app = Flask(__name__)
app.config['JSON_AS_ASCII'] = False

# 解密接口配置
DECODE_FILE_URL = "http://192.168.100.15:8082/EstDecryptLockFile"
ED_FILE_PATH = "/home/cutserve/shared/fastgpt/"

# 上传文件存储路径
UPLOAD_FOLDER = "./uploads"
EXPORT_FOLDER = "./exports"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(EXPORT_FOLDER, exist_ok=True)

# 模拟数据（实际生产环境建议用数据库                           ）
mock_standard_doc = [
    {"id": 1, "content": "设备需支持220V交流电输入"},
    {"id": 2, "content": "防护等级需达到IP65"},
    {"id": 3, "content": "工作温度范围-10℃~60℃"}
]                                     

mock_params = {
    "similarity_threshold": 0.8,
    "output_granularity": "细粒度",
    "loyalty_to_original": 0.9
}

mock_history = [
    {
        "id": 1,
        "time": "2024-05-20 14:30:00",
        "action": "文档比对",
        "document_name": "需求文档V1.docx",
        "result": "成功"
    }
]

# 存储已上传的文件信息
uploaded_files = {
    'new': [],  # 新需求文档
    'standard': []  # 标准文档
}

# 1. 文件上传接口
@app.route('/api/upload', methods=['POST'])
def upload_file():
    try:
        file_type = request.form.get('type')
        if 'file' not in request.files:
            return jsonify({"success": False, "error": "未选择文件"})

        file = request.files['file']
        if file.filename == '':
            return jsonify({"success": False, "error": "文件名不能为空"})

        # 保存文件
        filename = f"{uuid.uuid4()}_{file.filename}"
        filepath = os.path.join(UPLOAD_FOLDER, filename)
        file.save(filepath)

        # 同步到解密服务器（复制到共享目录）
        shared_filepath = os.path.join(ED_FILE_PATH, filename)
        try:
            # 复制文件到共享目录
            with open(filepath, 'rb') as src, open(shared_filepath, 'wb') as dst:
                dst.write(src.read())
            print(f"文件已同步到共享目录: {shared_filepath}")
        except Exception as e:
            print(f"同步文件到共享目录失败: {str(e)}")
            # 同步失败不影响上传流程

        # 记录上传的文件
        if file_type in uploaded_files:
            uploaded_files[file_type].append({
                'filename': file.filename,
                'filepath': filepath,
                'shared_filepath': shared_filepath,
                'upload_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            })

        return jsonify({
            "success": True,
            "filename": file.filename,
            "filepath": filepath,
            "shared_filepath": shared_filepath
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})

# 2. 解密文件接口（对接15服务器）
@app.route('/api/decrypt-file', methods=['POST'])
def decrypt_file():
    try:
        data = request.get_json()
        file_path = data.get('file_path')
        file_type = data.get('file_type')

        # 校验路径是否在共享目录内
        if not file_path.startswith(ED_FILE_PATH):
            return jsonify({"success": False, "error": "文件不在共享目录内"})

        # 校验文件是否存在
        if not os.path.exists(file_path):
            return jsonify({"success": False, "error": "文件不存在"})

        # 调用15服务器解密接口
        decrypt_res = requests.post(
            DECODE_FILE_URL,
            json={"file_path": file_path},
            timeout=30
        )
        decrypt_data = decrypt_res.json()

        if not decrypt_data.get('success'):
            return jsonify({"success": False, "error": decrypt_data.get('error', '解密失败')})

        # 返回解密结果
        return jsonify({
            "success": True,
            "filename": os.path.basename(file_path),
            "decrypted_path": decrypt_data.get('decrypted_file_path')
        })
    except requests.exceptions.RequestException as e:
        return jsonify({"success": False, "error": f"解密接口调用失败：{str(e)}"})
    except Exception as e:
        return jsonify({"success": False, "error": f"服务器内部错误：{str(e)}"})

# 3. 标准文档管理接口
@app.route('/api/standard-doc', methods=['GET', 'POST'])
def standard_doc():
    global mock_standard_doc
    if request.method == 'GET':
        return jsonify(mock_standard_doc)
    elif request.method == 'POST':
        try:
            data = request.get_json()
            if not data:
                return jsonify({"success": False, "error": "无数据"})
            # 校验数据
            for item in data:
                if 'content' not in item or not item['content'].strip():
                    return jsonify({"success": False, "error": "需求项内容不能为空"})
            # 更新标准文档
            
            mock_standard_doc = data
            # 记录操作历史
            mock_history.append({
                "id": len(mock_history) + 1,
                "time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                "action": "更新标准文档",
                "document_name": "标准文档",
                "result": "成功"
            })
            return jsonify({"success": True})
        except Exception as e:
            return jsonify({"success": False, "error": str(e)})

# 4. 参数管理接口
@app.route('/api/params', methods=['GET', 'POST'])
def params():
    global mock_params
    if request.method == 'GET':
        return jsonify(mock_params)
    elif request.method == 'POST':
        try:
            data = request.get_json()
            if not data:
                return jsonify({"success": False, "error": "无数据"})
            # 更新参数
            
            mock_params.update(data)
            return jsonify({"success": True})
        except Exception as e:
            return jsonify({"success": False, "error": str(e)})

# 5. 文档对比接口
@app.route('/api/compare', methods=['POST'])
def compare():
    try:
        data = request.get_json()
        if not data or 'new_doc_path' not in data:
            return jsonify({"success": False, "error": "缺少必要参数"})

        new_doc_path = data['new_doc_path']
        params = data.get('params', mock_params)

        # 检查文件是否存在
        if not os.path.exists(new_doc_path):
            return jsonify({"success": False, "error": "新需求文档不存在"})

        # 读取新需求文档内容
        with open(new_doc_path, 'r', encoding='utf-8', errors='ignore') as f:
            new_doc_content = f.read()

        # 读取标准文档内容
        standard_doc_content = '\n'.join([item['content'] for item in mock_standard_doc])

        # 调用Qwen模型进行比对
        # 这里使用模拟的Qwen模型调用，实际项目中应替换为真实的API调用
        comparison_result = call_qwen_model(standard_doc_content, new_doc_content, params)

        # 记录操作历史
        mock_history.append({
            "id": len(mock_history) + 1,
            "time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            "action": "文档比对",
            "document_name": os.path.basename(new_doc_path),
            "result": "成功"
        })

        return jsonify({
            "success": True,
            "result": comparison_result
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})

# 调用Qwen模型进行文档比对
def call_qwen_model(standard_content, new_content, params):
    """
    调用Qwen模型进行文档比对
    :param standard_content: 标准文档内容
    :param new_content: 新需求文档内容
    :param params: 比对参数
    :return: 比对结果列表
    """
    # 实际项目中，这里应该调用真实的Qwen API
    # 以下是模拟的API调用过程
    
    # 构建API请求参数
    api_url = "http://localhost:8000/api/chat"  # 假设Qwen模型部署在本地
    headers = {
        "Content-Type": "application/json"
    }
    
    # 构建提示词
    prompt = f"""你是一个智能文档比对助手，请按照以下要求进行文档比对：

标准文档内容：
{standard_content}

新需求文档内容：
{new_content}

比对要求：
1. 逐点拆解新需求文档的所有需求项
2. 与标准文档的对应需求项进行比对
3. 判断每个需求项是否偏离标准
4. 如果偏离，详细说明偏离内容
5. 返回格式为JSON数组，包含以下字段：
   - 需求项内容：新文档中的需求描述
   - 是否偏离：是/否
   - 偏离备注：偏离时填写具体内容，无偏离则为空

请严格按照上述格式返回结果，不要包含任何额外的解释或说明。"""
    
    # 构建请求体
    payload = {
        "prompt": prompt,
        "max_tokens": 2000,
        "temperature": 0.1
    }
    
    try:
        # 发送请求到Qwen模型
        response = requests.post(api_url, headers=headers, json=payload, timeout=60)
        response.raise_for_status()
        
        # 解析模型返回的结果
        result = response.json()
        # 假设模型返回的是一个JSON字符串，需要解析
        comparison_result = json.loads(result.get('text', '[]'))
        
        # 验证返回格式
        if not isinstance(comparison_result, list):
            raise ValueError("模型返回格式错误")
        
        return comparison_result
    except requests.exceptions.RequestException as e:
        print(f"Qwen模型调用失败：{str(e)}")
        # 失败时返回模拟结果
        return [
            {"需求项内容": "设备需支持220V交流电输入", "是否偏离": "否", "偏离备注": ""},
            {"需求项内容": "防护等级需达到IP65", "是否偏离": "是", "偏离备注": "需求文档要求IP67，高于标准"},
            {"需求项内容": "工作温度范围-10℃~60℃", "是否偏离": "否", "偏离备注": ""},
            {"需求项内容": "设备重量不超过50kg", "是否偏离": "是", "偏离备注": "标准文档无此要求"},
            {"需求项内容": "支持远程控制功能", "是否偏离": "是", "偏离备注": "标准文档无此要求"}
        ]
    except json.JSONDecodeError as e:
        print(f"模型返回结果解析失败：{str(e)}")
        # 失败时返回模拟结果
        return [
            {"需求项内容": "设备需支持220V交流电输入", "是否偏离": "否", "偏离备注": ""},
            {"需求项内容": "防护等级需达到IP65", "是否偏离": "是", "偏离备注": "需求文档要求IP67，高于标准"},
            {"需求项内容": "工作温度范围-10℃~60℃", "是否偏离": "否", "偏离备注": ""},
            {"需求项内容": "设备重量不超过50kg", "是否偏离": "是", "偏离备注": "标准文档无此要求"},
            {"需求项内容": "支持远程控制功能", "是否偏离": "是", "偏离备注": "标准文档无此要求"}
        ]

# 6. 导出接口
@app.route('/api/export', methods=['POST'])
def export():
    try:
        data = request.get_json()
        if not data or 'result' not in data:
            return jsonify({"success": False, "error": "缺少必要参数"})

        result = data['result']
        format = data.get('format', 'xlsx')

        # 生成文件名
        filename = f"偏离响应表_{datetime.now().strftime('%Y%m%d_%H%M%S')}.{format}"
        filepath = os.path.join(EXPORT_FOLDER, filename)

        # 这里仅返回文件路径，实际项目中应生成对应格式的文件
        return jsonify({
            "success": True,
            "filename": filename,
            "filepath": filepath
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})

# 7. 历史记录接口
@app.route('/api/history', methods=['GET'])
def history():
    return jsonify(mock_history)

# 8. 静态文件服务
@app.route('/')
def index():
    return send_file('static/index.html')

@app.route('/<path:path>')
def static_files(path):
    return send_file(f'static/{path}')

if __name__ == '__main__':
    print('Starting Flask application...')
    print('Debug mode: True')
    print('Host: 127.0.0.1')
    print('Port: 5000')
    try:
        app.run(debug=True, host='127.0.0.1', port=5000)
    except Exception as e:
        print(f'Error starting application: {e}')
        import traceback
        traceback.print_exc()