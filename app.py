from flask import Flask, render_template, request, jsonify
import re
import random
import json
import os
import openpyxl
from collections import defaultdict

app = Flask(__name__)

# 错误记录存储文件路径
ERROR_RECORDS_FILE = 'error_records.json'

# 错误记录存储 - 存储每道题的错误次数
error_records = defaultdict(int)  # {question_id: error_count}

def load_error_records():
    """从JSON文件加载错误记录"""
    global error_records
    try:
        if os.path.exists(ERROR_RECORDS_FILE):
            with open(ERROR_RECORDS_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                error_records = defaultdict(int, data)
                print(f"已加载 {len(error_records)} 条历史错误记录")
        else:
            print("未找到历史错误记录文件，将创建新的记录")
    except Exception as e:
        print(f"加载错误记录失败: {e}")
        error_records = defaultdict(int)

def save_error_records():
    """保存错误记录到JSON文件"""
    try:
        with open(ERROR_RECORDS_FILE, 'w', encoding='utf-8') as f:
            json.dump(dict(error_records), f, ensure_ascii=False, indent=2)
        print(f"已保存 {len(error_records)} 条错误记录到文件")
    except Exception as e:
        print(f"保存错误记录失败: {e}")

# 应用启动时加载历史数据
load_error_records()

def load_data_from_excel():
    """从Excel文件加载数据"""
    try:
        wb = openpyxl.load_workbook('硬盒包装失效模式.xlsx')
        ws = wb.active
        
        data = []
        for row in range(2, ws.max_row + 1):  # 跳过标题行
            id_val = ws.cell(row=row, column=1).value
            failure_mode = ws.cell(row=row, column=2).value
            importance = ws.cell(row=row, column=3).value
            description = ws.cell(row=row, column=4).value
            
            if id_val and failure_mode and importance and description:
                data.append({
                    "id": int(id_val),
                    "failure_mode": str(failure_mode).strip(),
                    "importance": str(importance).strip(),
                    "description": str(description).strip()
                })
        
        return data
    except Exception as e:
        print(f"读取Excel文件失败: {e}")
        # 如果读取失败，返回示例数据
        return [
            {
                "id": 1,
                "failure_mode": "盒内烟支排列错误",
                "importance": "Ⅲ",
                "description": "排列方式不符合设计要求"
            },
            {
                "id": 2,
                "failure_mode": "错牌",
                "importance": "Ⅰ",
                "description": "产品使用烟支、材料与下达标准任何一项不符合。"
            }
        ]

# 从Excel文件加载数据
SAMPLE_DATA = load_data_from_excel()

class QuizManager:
    def __init__(self):
        self.questions = SAMPLE_DATA
        self.current_question = None
        self.current_index = 0
        self.mode = "mixed"  # mixed, text_only, number_only
        
    def get_random_question(self):
        """获取随机题目"""
        if self.mode == "mixed":
            self.current_question = random.choice(self.questions)
        elif self.mode == "text_only":
            text_questions = [q for q in self.questions if not self.has_numbers(q['description'])]
            self.current_question = random.choice(text_questions) if text_questions else random.choice(self.questions)
        elif self.mode == "number_only":
            number_questions = [q for q in self.questions if self.has_numbers(q['description'])]
            self.current_question = random.choice(number_questions) if number_questions else random.choice(self.questions)
        
        self.current_index = self.questions.index(self.current_question)
        return self.current_question
    
    def get_next_question(self):
        """获取下一题"""
        self.current_index = (self.current_index + 1) % len(self.questions)
        self.current_question = self.questions[self.current_index]
        return self.current_question
    
    def process_description(self, description):
        """处理描述，将数字替换为空白括号"""
        # 使用正则表达式找到所有数字（包括小数）
        pattern = r'\d+(?:\.\d+)?'
        processed = re.sub(pattern, '（）', description)
        return processed
    
    def has_numbers(self, text):
        """检查文本是否包含数字"""
        return bool(re.search(r'\d', text))
    
    def get_question_data(self, question):
        """获取题目数据，处理描述"""
        question_data = question.copy()
        
        # 检查描述是否包含数字
        if self.has_numbers(question['description']):
            question_data['processed_description'] = self.process_description(question['description'])
            question_data['needs_fill'] = True
        else:
            question_data['processed_description'] = question['description']
            question_data['needs_fill'] = False
            
        # 添加序号信息
        question_data['sequence'] = f"{question['id']}/128"
        question_data['current_mode'] = self.mode
            
        return question_data

quiz_manager = QuizManager()

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/get_question')
def get_question():
    """获取随机题目"""
    question = quiz_manager.get_random_question()
    question_data = quiz_manager.get_question_data(question)
    return jsonify(question_data)

@app.route('/api/get_next_question')
def get_next_question():
    """获取下一题"""
    question = quiz_manager.get_next_question()
    question_data = quiz_manager.get_question_data(question)
    return jsonify(question_data)

@app.route('/api/get_answer')
def get_answer():
    """获取当前题目答案"""
    if quiz_manager.current_question:
        return jsonify({
            'importance': quiz_manager.current_question['importance'],
            'description': quiz_manager.current_question['description']
        })
    return jsonify({'error': 'No current question'})

@app.route('/api/check_answer', methods=['POST'])
def check_answer():
    """检查答案"""
    data = request.json
    user_importance = data.get('importance')
    user_fill_numbers = data.get('fill_numbers', [])
    is_final_submission = data.get('is_final_submission', False)  # 是否为最终提交
    
    if not quiz_manager.current_question:
        return jsonify({'error': 'No current question'})
    
    correct_importance = quiz_manager.current_question['importance']
    
    # 转换重要程度格式进行比较
    importance_map = {
        'I': 'Ⅰ',
        'II': 'Ⅱ', 
        'III': 'Ⅲ'
    }
    
    user_importance_mapped = importance_map.get(user_importance, user_importance)
    is_correct = user_importance_mapped == correct_importance
    
    # 检查填空数字是否正确（如果有的话）
    fill_correct = True
    if quiz_manager.has_numbers(quiz_manager.current_question['description']):
        # 提取原始数字
        numbers = re.findall(r'\d+(?:\.\d+)?', quiz_manager.current_question['description'])
        if len(user_fill_numbers) != len(numbers):
            fill_correct = False
        else:
            for i, num in enumerate(numbers):
                # 转换为浮点数进行比较，这样2.0和2会被认为是相等的
                try:
                    user_num = float(user_fill_numbers[i])
                    correct_num = float(num)
                    if abs(user_num - correct_num) > 0.001:  # 允许小的浮点数误差
                        fill_correct = False
                        break
                except (ValueError, TypeError):
                    # 如果转换失败，回退到字符串比较
                    if str(user_fill_numbers[i]) != str(num):
                        fill_correct = False
                        break
    
    # 将正确的重要程度转换为前端格式
    reverse_importance_map = {
        'Ⅰ': 'I',
        'Ⅱ': 'II',
        'Ⅲ': 'III'
    }
    
    correct_importance_frontend = reverse_importance_map.get(correct_importance, correct_importance)
    
    # 记录错误次数（仅针对数字填空模式）
    # 只判断数字填写是否有错误，不考虑重要程度
    is_number_mode = quiz_manager.has_numbers(quiz_manager.current_question['description'])
    
    # 只有在最终提交且数字填空错误时才记录错误
    if is_number_mode and not fill_correct and is_final_submission:
        question_id = quiz_manager.current_question['id']
        error_records[question_id] += 1
        # 立即保存到JSON文件
        save_error_records()
    
    return jsonify({
        'correct': is_correct and fill_correct,
        'importance_correct': is_correct,
        'fill_correct': fill_correct,
        'correct_importance': correct_importance_frontend,
        'correct_description': quiz_manager.current_question['description'],
        'correct_numbers': numbers if quiz_manager.has_numbers(quiz_manager.current_question['description']) else []
    })

@app.route('/api/set_mode', methods=['POST'])
def set_mode():
    """设置出题模式"""
    data = request.json
    mode = data.get('mode', 'mixed')
    
    if mode in ['mixed', 'text_only', 'number_only']:
        quiz_manager.mode = mode
        return jsonify({'success': True, 'mode': mode})
    else:
        return jsonify({'error': 'Invalid mode'})

@app.route('/data')
def data_page():
    """数据展示页面"""
    return render_template('data.html')

@app.route('/history')
def history_page():
    """历史记录页面"""
    return render_template('history.html')

@app.route('/api/get_error_records')
def get_error_records():
    """获取错误记录统计"""
    # 获取所有数字填空模式的题目
    number_questions = [q for q in SAMPLE_DATA if quiz_manager.has_numbers(q['description'])]
    
    # 创建错误统计列表
    error_stats = []
    for question in number_questions:
        question_id = question['id']
        error_count = error_records.get(question_id, 0)
        
        if error_count > 0:  # 只显示有错误记录的题目
            error_stats.append({
                'id': question_id,
                'failure_mode': question['failure_mode'],
                'description': question['description'],
                'importance': question['importance'],
                'error_count': error_count
            })
    
    # 按错误次数从高到低排序
    error_stats.sort(key=lambda x: x['error_count'], reverse=True)
    
    return jsonify({
        'error_records': error_stats,
        'total_errors': sum(error_records.values()),
        'total_questions_with_errors': len(error_stats)
    })

@app.route('/api/save_error_records', methods=['POST'])
def api_save_error_records():
    """手动保存错误记录"""
    try:
        save_error_records()
        return jsonify({'success': True, 'message': '错误记录已保存'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'保存失败: {str(e)}'})

@app.route('/api/clear_error_records', methods=['POST'])
def clear_error_records():
    """清空所有错误记录"""
    global error_records
    try:
        error_records.clear()
        save_error_records()
        return jsonify({'success': True, 'message': '历史记录已清空'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'清空失败: {str(e)}'})

@app.route('/api/get_all_data')
def get_all_data():
    """获取所有数据，支持分页和筛选"""
    page = int(request.args.get('page', 1))
    per_page = int(request.args.get('per_page', 20))
    failure_mode_filter = request.args.get('failure_mode', '')
    importance_filter = request.args.get('importance', '')
    
    # 获取所有数据
    all_data = SAMPLE_DATA.copy()
    
    # 应用筛选
    filtered_data = all_data
    if failure_mode_filter:
        # 模糊匹配失效模式
        filtered_data = [item for item in filtered_data if failure_mode_filter.lower() in item['failure_mode'].lower()]
    if importance_filter:
        filtered_data = [item for item in filtered_data if item['importance'] == importance_filter]
    
    # 计算分页信息
    total_items = len(filtered_data)
    total_pages = (total_items + per_page - 1) // per_page
    
    # 获取当前页数据
    start_index = (page - 1) * per_page
    end_index = start_index + per_page
    page_data = filtered_data[start_index:end_index]
    
    # 获取筛选选项
    failure_modes = list(set([item['failure_mode'] for item in all_data]))
    importance_levels = list(set([item['importance'] for item in all_data]))
    
    return jsonify({
        'data': page_data,
        'pagination': {
            'current_page': page,
            'total_pages': total_pages,
            'total_items': total_items,
            'per_page': per_page,
            'has_prev': page > 1,
            'has_next': page < total_pages
        },
        'filters': {
            'failure_modes': sorted(failure_modes),
            'importance_levels': sorted(importance_levels)
        }
    })

   
if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5555)
