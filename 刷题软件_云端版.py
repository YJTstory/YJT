import streamlit as st
import pandas as pd
import random
import re
import json
import os
from supabase import create_client, Client

# 初始化Supabase客户端（从环境变量读取配置，部署时在Streamlit Cloud配置）
SUPABASE_URL = os.getenv("SUPABASE_URL")
SUPABASE_KEY = os.getenv("SUPABASE_KEY")
supabase: Client = None
if SUPABASE_URL and SUPABASE_KEY:
    supabase = create_client(SUPABASE_URL, SUPABASE_KEY)

# 页面配置
st.set_page_config(page_title="自定义刷题软件-云端版", page_icon="📚", layout="wide")

# 初始化会话状态
def init_session_state():
    defaults = {
        'user': None,
        'questions': None,
        'current_idx': 0,
        'correct': 0,
        'wrong': 0,
        'wrong_questions': [],  # 错题本，每个元素是{'question': 题目, 'retry_count': 已连续做对次数}
        'mode': '顺序刷题',
        'shuffle_question': False,
        'shuffle_option': False,
        'exam_answers': {},  # 考试模式下的用户答案
        'exam_finished': False,
        'question_status': {},  # 题目的状态：0=未做，1=做对，2=做错
        'answered_questions': set(),  # 已经提交过答案的题目索引
        'question_answer_info': {},  # 每道题的答案信息：用户答案、正确答案、是否正确
        'shuffled_options_cache': {},  # 缓存打乱后的选项，避免每次都变
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value

# 从云端加载用户状态
def load_cloud_state(user_id):
    if not supabase:
        return None
    try:
        response = supabase.table('user_states').select('state').eq('user_id', user_id).single().execute()
        if response.data:
            return response.data['state']
    except:
        # 没有找到用户的状态，返回None
        pass
    return None

# 保存状态到云端
def save_cloud_state(user_id):
    if not supabase or not user_id:
        return
    try:
        # 要保存的状态
        save_keys = ['questions', 'current_idx', 'correct', 'wrong', 'wrong_questions', 'mode', 'shuffle_question', 'shuffle_option', 'question_status', 'answered_questions', 'question_answer_info', 'shuffled_options_cache']
        state = {}
        for key in save_keys:
            if key in st.session_state:
                # 把set转成list，才能json序列化
                if key == 'answered_questions':
                    state[key] = list(st.session_state[key])
                else:
                    state[key] = st.session_state[key]
        
        #  Upsert：有就更新，没有就插入
        supabase.table('user_states').upsert({
            'user_id': user_id,
            'state': state,
            'updated_at': 'now()'
        }).execute()
    except Exception as e:
        st.error(f"保存状态失败：{str(e)}")

# 用户登录函数
def login(email, password):
    try:
        res = supabase.auth.sign_in_with_password({"email": email, "password": password})
        st.session_state.user = res.user
        # 加载用户的云端状态
        saved_state = load_cloud_state(res.user.id)
        if saved_state:
            # 把云端的状态加载到session_state
            for key, value in saved_state.items():
                if key == 'answered_questions':
                    st.session_state[key] = set(value)
                else:
                    st.session_state[key] = value
        st.rerun()
    except Exception as e:
        st.error(f"登录失败：{str(e)}")

# 用户注册函数
def register(email, password):
    try:
        res = supabase.auth.sign_up({"email": email, "password": password})
        st.success("注册成功！请先验证你的邮箱，然后登录。")
    except Exception as e:
        st.error(f"注册失败：{str(e)}")

# 用户登出
def logout():
    if supabase:
        supabase.auth.sign_out()
    # 重置所有状态
    for key in list(st.session_state.keys()):
        del st.session_state[key]
    init_session_state()
    st.rerun()

# 初始化状态
init_session_state()

# 如果没有配置Supabase，提示用户
if not supabase:
    st.error("请先配置Supabase环境变量：SUPABASE_URL 和 SUPABASE_KEY，才能使用云端同步功能！")
    st.stop()

# 如果用户未登录，显示登录/注册页面
if not st.session_state.user:
    st.title("📚 自定义刷题软件-云端版")
    st.write("登录你的账号，即可多端同步刷题进度！")
    
    tab1, tab2 = st.tabs(["登录", "注册"])
    with tab1:
        email = st.text_input("邮箱", key="login_email")
        password = st.text_input("密码", type="password", key="login_password")
        if st.button("登录"):
            login(email, password)
    with tab2:
        email = st.text_input("邮箱", key="reg_email")
        password = st.text_input("密码", type="password", key="reg_password")
        if st.button("注册"):
            register(email, password)
    st.stop()

# ------------------- 以下是原来的刷题逻辑，完全保留 -------------------
# 标题和用户信息
col_title, col_logout = st.columns([5,1])
with col_title:
    st.title("📚 自定义刷题软件-云端版")
    st.write("适配你的题目格式，支持多种刷题模式，多端同步进度！")
with col_logout:
    st.write(f"欢迎你，{st.session_state.user.email}")
    if st.button("退出登录"):
        logout()

# 导入方式选择
tab1, tab2 = st.tabs(["📁 上传Excel文件", "📝 直接粘贴你的题目（一键导入！）"])
with tab1:
    # 文件上传组件
    uploaded_file = st.file_uploader("上传你的Excel题库文件", type=["xlsx", "xls"])
    if uploaded_file is not None:
        try:
            # 读取Excel文件
            df = pd.read_excel(uploaded_file)
            
            # 检查必要的列是否存在
            required_cols = ['题目', 'A', 'B', 'C', 'D', '答案']
            if not all(col in df.columns for col in required_cols):
                st.error(f"Excel文件格式错误！需要包含以下基础列：{', '.join(required_cols)}，你可以额外添加`题型`列来支持多选和判断题")
            else:
                # 转换为题目字典列表
                questions = df.to_dict('records')
                # 重置状态
                st.session_state.questions = questions
                st.session_state.current_idx = 0
                st.session_state.correct = 0
                st.session_state.wrong = 0
                st.session_state.exam_answers = {}
                st.session_state.exam_finished = False
                st.session_state.question_status = {}
                st.session_state.answered_questions = set()
                st.session_state.question_answer_info = {}
                st.session_state.shuffled_options_cache = {}  # 清空缓存
                save_cloud_state(st.session_state.user.id)
                st.success(f"✅ 成功导入 {len(questions)} 道题目！")
                st.rerun()
        except Exception as e:
            st.error(f"读取文件出错了：{str(e)}")
with tab2:
    st.write("我已经适配了你给的题目格式！你直接把所有题目复制粘贴到这里就行，不用改任何东西，一键解析！")
    st.code("""
Q1. 工学一体化课堂教学活动设计中的学习内容不包括以下哪一项？（单选，10.00分）
A
实践知识
B
理论知识
C
娱乐知识
D
职业素养
正确答案：C
Q5. 工学一体化课堂教学活动设计包含哪些关键部分？（多选，10分）
A
学习任务描述
B
学生情况分析
C
学习环节和教学单元
D
教师个人背景
正确答案: A, B, C
    """)
    text_input = st.text_area("粘贴你的所有题目到这里：", height=400, placeholder="把你Word里的题目全选复制，粘贴到这里就行，不用改格式！")
    if st.button("🚀 一键解析所有题目"):
        if not text_input.strip():
            st.warning("请先粘贴你的题目内容！")
        else:
            try:
                # 按空行分割成不同的题目块
                blocks = [block.strip() for block in text_input.split('\n\n') if block.strip()]
                questions = []
                for block in blocks:
                    lines = [line.strip() for line in block.split('\n') if line.strip()]
                    if len(lines) < 2:
                        continue
                    
                    # 优先适配你的格式：Q开头的题目
                    if lines[0].startswith('Q'):
                        # 处理题目行
                        q_line = lines[0]
                        q_title = re.sub(r'^Q\d+\.\s*', '', q_line)
                        
                        # 自动识别题型
                        q_type = '单选'
                        if '多选' in q_title:
                            q_type = '多选'
                        elif '判断' in q_title:
                            q_type = '判断'
                        
                        # 处理选项：你的格式里字母单独一行，下一行是内容
                        options = {'A': '', 'B': '', 'C': '', 'D': ''}
                        # 遍历选项行
                        i = 1
                        while i < len(lines)-1:
                            opt_char = lines[i].strip()
                            if opt_char in ['A', 'B', 'C', 'D']:
                                options[opt_char] = lines[i+1].strip()
                                i += 2
                            else:
                                i += 1
                        
                        # 处理答案行，支持单选和多选，提取所有字母
                        answer_line = lines[-1]
                        # 先提取正确答案后面的所有内容
                        match = re.search(r'正确答案[：:]\s*(.+)', answer_line)
                        if match:
                            answer_part = match.group(1)
                            # 去掉所有的逗号、空格，只保留字母
                            answer = re.sub(r'[^A-D]', '', answer_part).upper()
                        else:
                            # 兼容旧格式
                            answer = re.sub(r'^正确答案[：:]\s*', '', answer_line)
                            answer = answer.replace('，', '').replace(',', '').replace(' ', '').strip().upper()
                        
                        # 组装题目
                        question = {
                            '题目': q_title,
                            'A': options['A'],
                            'B': options['B'],
                            'C': options['C'],
                            'D': options['D'],
                            '答案': answer,
                            '题型': q_type
                        }
                        questions.append(question)
                        continue
                    
                    # 否则，尝试原来的标准文本格式
                    else:
                        # 处理题目行，去掉开头的数字序号
                        q_line = lines[0]
                        q_title = re.sub(r'^\d+\.\s*', '', q_line)
                        
                        # 处理选项、答案、题型
                        options = {'A': '', 'B': '', 'C': '', 'D': ''}
                        answer = ''
                        q_type = '单选'
                        for line in lines[1:]:
                            if line.startswith(('A.', 'A：', 'A:')):
                                options['A'] = re.sub(r'^A[.:：]\s*', '', line)
                            elif line.startswith(('B.', 'B：', 'B:')):
                                options['B'] = re.sub(r'^B[.:：]\s*', '', line)
                            elif line.startswith(('C.', 'C：', 'C:')):
                                options['C'] = re.sub(r'^C[.:：]\s*', '', line)
                            elif line.startswith(('D.', 'D：', 'D:')):
                                options['D'] = re.sub(r'^D[.:：]\s*', '', line)
                            elif line.startswith(('答案.', '答案：', '答案:')):
                                # 提取答案，支持多选
                                match = re.search(r'答案[：:]\s*(.+)', line)
                                if match:
                                    answer_part = match.group(1)
                                    answer = re.sub(r'[^A-D]', '', answer_part).upper()
                                else:
                                    answer = re.sub(r'^答案[.:：]\s*', '', line).replace('，', '').replace(',', '').replace(' ', '').strip().upper()
                            elif line.startswith(('题型.', '题型：', '题型:')):
                                q_type = re.sub(r'^题型[.:：]\s*', '', line).strip()
                        
                        # 组装题目
                        question = {
                            '题目': q_title,
                            'A': options['A'],
                            'B': options['B'],
                            'C': options['C'],
                            'D': options['D'],
                            '答案': answer,
                            '题型': q_type
                        }
                        questions.append(question)
                
                if len(questions) == 0:
                    st.error("没有解析到题目，请检查内容是否正确！")
                else:
                    # 重置状态
                    st.session_state.questions = questions
                    st.session_state.current_idx = 0
                    st.session_state.correct = 0
                    st.session_state.wrong = 0
                    st.session_state.exam_answers = {}
                    st.session_state.exam_finished = False
                    st.session_state.question_status = {}
                    st.session_state.answered_questions = set()
                    st.session_state.question_answer_info = {}
                    st.session_state.shuffled_options_cache = {}  # 清空缓存
                    save_cloud_state(st.session_state.user.id)
                    st.success(f"🎉 一键解析完成！成功导入 {len(questions)} 道题目！")
                    st.rerun()
            except Exception as e:
                st.error(f"解析出错了：{str(e)}，你可以把你的题目发给我，我帮你处理！")
# 刷题界面
if st.session_state.questions is not None:
    # 模式选择
    col1, col2 = st.columns(2)
    with col1:
        mode_options = ['顺序刷题', '错序刷题', '考试模式']
        # 处理刷错题模式的默认index
        current_mode = st.session_state.mode
        if current_mode in mode_options:
            default_index = mode_options.index(current_mode)
        else:
            default_index = 0
        selected_mode = st.selectbox(
            "选择刷题模式：",
            mode_options,
            index=default_index
        )
        if selected_mode != st.session_state.mode:
            # 切换模式，重置进度
            st.session_state.mode = selected_mode
            st.session_state.current_idx = 0
            st.session_state.correct = 0
            st.session_state.wrong = 0
            st.session_state.exam_answers = {}
            st.session_state.exam_finished = False
            st.session_state.question_status = {}
            st.session_state.answered_questions = set()
            st.session_state.question_answer_info = {}
            st.session_state.shuffled_options_cache = {}  # 清空缓存
            
            # 如果是错序或者考试，打乱题目顺序
            if selected_mode in ['错序刷题', '考试模式']:
                if selected_mode == '考试模式':
                    # 考试模式，最多抽100题
                    exam_count = min(100, len(st.session_state.questions))
                    st.session_state.current_questions = random.sample(st.session_state.questions, exam_count)
                else:
                    # 错序刷题，打乱所有题
                    st.session_state.current_questions = random.sample(st.session_state.questions, len(st.session_state.questions))
            else:
                # 顺序刷题，按原来的顺序
                st.session_state.current_questions = st.session_state.questions
            
            save_cloud_state(st.session_state.user.id)
            st.rerun()
    
    with col2:
        old_shuffle = st.session_state.shuffle_option
        shuffle_option = st.checkbox("打乱选项顺序（防止背答案位置）", value=st.session_state.shuffle_option)
        if shuffle_option != old_shuffle:
            st.session_state.shuffle_option = shuffle_option
            st.session_state.shuffled_options_cache = {}  # 切换开关的时候清空缓存
            save_cloud_state(st.session_state.user.id)
            st.rerun()
    # 初始化当前题目列表
    if 'current_questions' not in st.session_state:
        if st.session_state.mode == '顺序刷题':
            st.session_state.current_questions = st.session_state.questions
        else:
            if st.session_state.mode == '考试模式':
                exam_count = min(100, len(st.session_state.questions))
                st.session_state.current_questions = random.sample(st.session_state.questions, exam_count)
            else:
                st.session_state.current_questions = random.sample(st.session_state.questions, len(st.session_state.questions))
    current_questions = st.session_state.current_questions
    total = len(current_questions)
    done = st.session_state.current_idx
    # 功能按钮区
    col1, col2 = st.columns(2)
    with col1:
        if st.button("📝 开始刷错题"):
            if len(st.session_state.wrong_questions) > 0:
                st.session_state.mode = '刷错题'
                st.session_state.current_idx = 0
                st.session_state.correct = 0
                st.session_state.wrong = 0
                # 错题按顺序
                wrong_q_list = [q['question'] for q in st.session_state.wrong_questions]
                st.session_state.current_questions = wrong_q_list
                st.session_state.question_status = {}
                st.session_state.answered_questions = set()
                st.session_state.question_answer_info = {}
                st.session_state.shuffled_options_cache = {}  # 清空缓存
                save_cloud_state(st.session_state.user.id)
                st.rerun()
            else:
                st.info("太棒了！你还没有错题哦~")
    
    with col2:
        shuffled = st.checkbox("🎲 随机题目顺序（仅对当前模式生效）", value=st.session_state.shuffle_question)
        if shuffled != st.session_state.shuffle_question:
            st.session_state.shuffle_question = shuffled
            if shuffled:
                random.shuffle(current_questions)
            st.session_state.shuffled_options_cache = {}  # 清空缓存
            save_cloud_state(st.session_state.user.id)
            st.rerun()
    # 进度条
    progress = done / total if total > 0 else 0
    if st.session_state.mode != '考试模式' or st.session_state.exam_finished:
        st.progress(progress, text=f"刷题进度：{done}/{total}")
        
        # 统计信息
        col_stat1, col_stat2, col_stat3 = st.columns(3)
        with col_stat1:
            st.metric("已做对", st.session_state.correct)
        with col_stat2:
            st.metric("已做错", st.session_state.wrong)
        with col_stat3:
            accuracy = st.session_state.correct / done if done > 0 else 0
            st.metric("当前正确率", f"{accuracy:.2%}")
    # 考试模式未完成的话，只显示进度
    if st.session_state.mode == '考试模式' and not st.session_state.exam_finished:
        st.progress(progress, text=f"考试进度：{done}/{total}，所有题答完才会出答案哦！")
    # 侧边栏：题本功能
    with st.sidebar:
        st.subheader("📋 题本")
        st.write("点击下面的题号，直接跳转到对应题目：")
        # 分栏显示题号，一行5个
        cols = st.columns(5)
        for i in range(total):
            col_idx = i % 5
            with cols[col_idx]:
                # 获取题的状态
                status = st.session_state.question_status.get(str(i), 0)
                # 按钮的颜色
                if status == 1:
                    # 做对了，绿色
                    btn_label = f"✅{i+1}"
                elif status == 2:
                    # 做错了，红色
                    btn_label = f"❌{i+1}"
                else:
                    # 未做
                    btn_label = f"{i+1}"
                # 按钮
                if st.button(btn_label, key=f"jump_{i}"):
                    st.session_state.current_idx = i
                    save_cloud_state(st.session_state.user.id)
                    st.rerun()
        
        st.divider()
        st.subheader("📋 错题本")
        st.write(f"当前错题数量：{len(st.session_state.wrong_questions)}")
        if len(st.session_state.wrong_questions) > 0:
            st.write("错题需要连续做对3次，才会自动移出错题本哦！")
        else:
            st.write("暂无错题，继续加油！")
    # 显示当前题目
    if st.session_state.current_idx < total:
        q = current_questions[st.session_state.current_idx]
        question_type = q.get('题型', '单选').strip()
        current_q_idx = str(st.session_state.current_idx)
        
        st.subheader(f"第 {st.session_state.current_idx + 1} 题（{question_type}）")
        st.markdown(f"**题目：** {q['题目']}")
        
        # 处理原始选项
        raw_options = [
            ('A', q['A']),
            ('B', q['B']),
            ('C', q['C']),
            ('D', q['D'])
        ]
        # 如果是判断题，只保留前两个
        if question_type == '判断':
            raw_options = raw_options[:2]
        
        # 打乱选项顺序，只打乱一次，缓存起来，并且重新分配ABCD
        if st.session_state.shuffle_option:
            # 检查缓存里有没有
            if current_q_idx not in st.session_state.shuffled_options_cache:
                # 第一次，打乱原始选项
                random.shuffle(raw_options)
                # 重新分配新的字母，A、B、C、D按顺序
                new_options = []
                new_to_old = {}  # 新字母 -> 旧字母的映射
                new_chars = ['A', 'B', 'C', 'D'][:len(raw_options)]
                for i, (old_char, content) in enumerate(raw_options):
                    new_char = new_chars[i]
                    new_options.append((new_char, content))
                    new_to_old[new_char] = old_char
                # 缓存起来
                st.session_state.shuffled_options_cache[current_q_idx] = {
                    'options': new_options,
                    'new_to_old': new_to_old
                }
                save_cloud_state(st.session_state.user.id)
            # 用缓存的
            cache = st.session_state.shuffled_options_cache[current_q_idx]
            options = cache['options']
            new_to_old = cache['new_to_old']
        else:
            # 不打乱，用原来的
            options = raw_options
            new_to_old = None
        
        # 根据题型处理选项
        user_answer = None
        already_answered = current_q_idx in st.session_state.answered_questions
        answer_info = st.session_state.question_answer_info.get(current_q_idx, None)
        
        if question_type == '判断' or question_type == '单选':
            # 单选/判断
            opt_labels = [f"{char}. {content}" for char, content in options]
            if st.session_state.mode == '考试模式' and not st.session_state.exam_finished:
                # 考试模式，记录答案
                default = st.session_state.exam_answers.get(current_q_idx, None)
                default_idx = opt_labels.index(default) if default in opt_labels else None
                user_answer = st.radio(
                    "请选择你的答案：",
                    opt_labels,
                    index=default_idx,
                    key=f"exam_q_{current_q_idx}"
                )
                # 保存答案
                if user_answer:
                    st.session_state.exam_answers[current_q_idx] = user_answer
            else:
                # 非考试模式，如果已经回答过，就不能改了
                if already_answered:
                    # 已经回答过，显示之前的答案
                    default = answer_info['user_answer'] if answer_info else None
                    default_idx = opt_labels.index(default) if default in opt_labels else None
                    user_answer = st.radio(
                        "请选择你的答案：",
                        opt_labels,
                        index=default_idx,
                        key=f"q_{current_q_idx}",
                        disabled=True
                    )
                else:
                    user_answer = st.radio(
                        "请选择你的答案：",
                        opt_labels,
                        index=None,
                        key=f"q_{current_q_idx}"
                    )
        elif question_type == '多选':
            # 多选题
            st.write("请选择你的答案（可多选）：")
            user_selected = []
            opt_labels = [f"{char}. {content}" for char, content in options]
            for i, opt in enumerate(opt_labels):
                if st.session_state.mode == '考试模式' and not st.session_state.exam_finished:
                    # 考试模式，记录
                    checked = st.checkbox(opt, key=f"exam_check_{current_q_idx}_{i}", value=st.session_state.exam_answers.get(f"{current_q_idx}_{i}", False))
                    if checked:
                        user_selected.append(opt[0])
                        st.session_state.exam_answers[f"{current_q_idx}_{i}"] = True
                else:
                    if already_answered:
                        # 已经回答过，不能改
                        checked = st.checkbox(opt, key=f"check_{current_q_idx}_{i}", value=answer_info['checks'].get(f"{current_q_idx}_{i}", False) if answer_info else False, disabled=True)
                        if checked:
                            user_selected.append(opt[0])
                    else:
                        checked = st.checkbox(opt, key=f"check_{current_q_idx}_{i}")
                        if checked:
                            user_selected.append(opt[0])
            user_answer = user_selected
        # 显示答案信息，如果已经回答过
        if already_answered and answer_info:
            # 把正确答案的字母，转成对应的选项内容，支持多选
            correct_ans_char = answer_info['correct_answer']
            correct_ans_content = []
            for c in correct_ans_char:
                correct_ans_content.append(q.get(c, c))
            correct_ans_content = '、'.join(correct_ans_content)
            if answer_info['is_correct']:
                st.success(f"🎉 你之前的回答正确！正确答案是：{correct_ans_content}")
            else:
                st.error(f"❌ 你之前的回答错误，正确答案是：{correct_ans_content}")
        # 提交按钮
        if st.session_state.mode != '考试模式' and not already_answered:
            # 非考试模式，且没回答过
            if st.button("✅ 提交答案"):
                # 检查答案
                if user_answer is None or (isinstance(user_answer, list) and len(user_answer) == 0):
                    st.warning("请先选择一个答案再提交哦！")
                else:
                    correct_ans = str(q['答案']).strip().upper()
                    is_correct = False
                    user_ans = None
                    checks = {}
                    if question_type == '多选':
                        # 多选，把用户选的新字母，转成旧字母
                        user_old_ans = []
                        for new_char in user_answer:
                            if new_to_old:
                                user_old_ans.append(new_to_old[new_char])
                            else:
                                user_old_ans.append(new_char)
                        user_ans_sorted = ''.join(sorted(user_old_ans))
                        correct_ans_sorted = ''.join(sorted(correct_ans))
                        is_correct = (user_ans_sorted == correct_ans_sorted)
                        user_ans = user_answer
                        # 保存多选的check状态
                        for i, opt in enumerate(opt_labels):
                            checks[f"{current_q_idx}_{i}"] = st.session_state.exam_answers.get(f"{current_q_idx}_{i}", False)
                    else:
                        # 单选，把用户选的新字母，转成旧字母
                        user_new_char = user_answer[0].strip().upper()
                        if new_to_old:
                            user_old_char = new_to_old[user_new_char]
                        else:
                            user_old_char = user_new_char
                        is_correct = (user_old_char == correct_ans)
                        user_ans = user_answer
                    
                    # 保存答案信息
                    st.session_state.question_answer_info[current_q_idx] = {
                        'user_answer': user_answer,
                        'correct_answer': correct_ans,
                        'is_correct': is_correct,
                        'checks': checks
                    }
                    
                    # 标记已经回答过
                    st.session_state.answered_questions.add(current_q_idx)
                    
                    # 处理对错
                    if is_correct:
                        # 把正确答案的字母转成内容
                        correct_ans_content = []
                        for c in correct_ans:
                            correct_ans_content.append(q.get(c, c))
                        correct_ans_content = '、'.join(correct_ans_content)
                        st.success(f"🎉 回答正确！正确答案是：{correct_ans_content}")
                        st.session_state.correct += 1
                        st.session_state.question_status[current_q_idx] = 1
                        # 如果是错题本里的题，更新计数
                        if st.session_state.mode == '刷错题':
                            # 找到这个错题
                            for idx, wrong_q in enumerate(st.session_state.wrong_questions):
                                if wrong_q['question'] == q:
                                    wrong_q['retry_count'] += 1
                                    # 连续三次对，移出错题本
                                    if wrong_q['retry_count'] >= 3:
                                        st.session_state.wrong_questions.pop(idx)
                                        st.success("这道题你已经连续做对3次啦，已经帮你移出错题本了！")
                                    break
                    else:
                        # 把正确答案的字母转成内容
                        correct_ans_content = []
                        for c in correct_ans:
                            correct_ans_content.append(q.get(c, c))
                        correct_ans_content = '、'.join(correct_ans_content)
                        st.error(f"❌ 回答错误，正确答案是：{correct_ans_content}")
                        st.session_state.wrong += 1
                        st.session_state.question_status[current_q_idx] = 2
                        # 加入错题本，重置计数
                        if st.session_state.mode != '刷错题':
                            # 检查是否已经在错题本里
                            exist = False
                            for wrong_q in st.session_state.wrong_questions:
                                if wrong_q['question'] == q:
                                    wrong_q['retry_count'] = 0
                                    exist = True
                                    break
                            if not exist:
                                st.session_state.wrong_questions.append({
                                    'question': q,
                                    'retry_count': 0
                                })
                    
                    save_cloud_state(st.session_state.user.id)
                    st.rerun()
        elif st.session_state.mode == '考试模式' and not st.session_state.exam_finished:
            # 考试模式，提交所有答案
            if st.button("📝 提交所有答案，结束考试"):
                # 处理所有答案
                correct_count = 0
                wrong_count = 0
                for i in range(total):
                    q_i = current_questions[i]
                    q_type_i = q_i.get('题型', '单选').strip()
                    correct_ans_i = str(q_i['答案']).strip().upper()
                    q_i_idx = str(i)
                    
                    # 获取用户的答案
                    if q_type_i == '多选':
                        user_ans_i = []
                        for j in range(4):
                            if st.session_state.exam_answers.get(f"{i}_{j}", False):
                                # 转成旧字母
                                cache = st.session_state.shuffled_options_cache.get(q_i_idx, None)
                                if cache:
                                    new_char = ['A','B','C','D'][j]
                                    old_char = cache['new_to_old'][new_char]
                                    user_ans_i.append(old_char)
                                else:
                                    user_ans_i.append(chr(ord('A')+j))
                        user_ans_sorted = ''.join(sorted(user_ans_i))
                        correct_ans_sorted = ''.join(sorted(correct_ans_i))
                        if user_ans_sorted == correct_ans_sorted:
                            correct_count +=1
                            st.session_state.question_status[q_i_idx] = 1
                        else:
                            wrong_count +=1
                            st.session_state.question_status[q_i_idx] = 2
                            # 加入错题本
                            exist = False
                            for wrong_q in st.session_state.wrong_questions:
                                if wrong_q['question'] == q_i:
                                    wrong_q['retry_count'] = 0
                                    exist = True
                                    break
                            if not exist:
                                st.session_state.wrong_questions.append({
                                    'question': q_i,
                                    'retry_count': 0
                                })
                    else:
                        user_ans_i = st.session_state.exam_answers.get(q_i_idx, None)
                        if user_ans_i:
                            # 转成旧字母
                            cache = st.session_state.shuffled_options_cache.get(q_i_idx, None)
                            if cache:
                                user_new_char = user_ans_i[0].strip().upper()
                                user_old_char = cache['new_to_old'][user_new_char]
                            else:
                                user_old_char = user_ans_i[0].strip().upper()
                            if user_old_char == correct_ans_i:
                                correct_count +=1
                                st.session_state.question_status[q_i_idx] = 1
                            else:
                                wrong_count +=1
                                st.session_state.question_status[q_i_idx] = 2
                                # 加入错题本
                                exist = False
                                for wrong_q in st.session_state.wrong_questions:
                                    if wrong_q['question'] == q_i:
                                        wrong_q['retry_count'] = 0
                                        exist = True
                                        break
                                if not exist:
                                    st.session_state.wrong_questions.append({
                                        'question': q_i,
                                        'retry_count': 0
                                    })
                
                # 更新状态
                st.session_state.correct = correct_count
                st.session_state.wrong = wrong_count
                st.session_state.exam_finished = True
                save_cloud_state(st.session_state.user.id)
                st.rerun()
        
        # 如果已经回答过，显示下一题的按钮
        if already_answered and st.session_state.current_idx < total -1:
            if st.button("➡️ 下一题"):
                st.session_state.current_idx += 1
                save_cloud_state(st.session_state.user.id)
                st.rerun()
        elif st.session_state.exam_finished and st.session_state.current_idx < total -1:
            if st.button("➡️ 下一题"):
                st.session_state.current_idx += 1
                save_cloud_state(st.session_state.user.id)
                st.rerun()
    
    else:
        # 本轮完成
        st.success("🎉 本轮刷题全部完成啦！")
        st.subheader("📊 本次刷题总结")
        col_sum1, col_sum2, col_sum3, col_sum4 = st.columns(4)
        with col_sum1:
            st.metric("总题数", total)
        with col_sum2:
            st.metric("做对题数", st.session_state.correct)
        with col_sum3:
            st.metric("做错题数", st.session_state.wrong)
        with col_sum4:
            st.metric("整体正确率", f"{st.session_state.correct/total:.2%}")
        
        if len(st.session_state.wrong_questions) > 0:
            st.info(f"当前你的错题本中共有 {len(st.session_state.wrong_questions)} 道错题，点击「开始刷错题」可以针对性复习！")
# 每次交互都保存状态
save_cloud_state(st.session_state.user.id)
