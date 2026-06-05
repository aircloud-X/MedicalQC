import sys
import os
import traceback

# PyInstaller --onefile 把文件解压到 sys._MEIPASS 临时目录
if getattr(sys, 'frozen', False):
    BUNDLE_DIR = sys._MEIPASS       # 只读，excel、templates 在这里
    BASE_DIR = os.path.dirname(sys.executable)  # 可写，db 放这里
else:
    BUNDLE_DIR = os.path.dirname(os.path.abspath(__file__))
    BASE_DIR = BUNDLE_DIR

os.environ['BUNDLE_DIR'] = BUNDLE_DIR
os.environ['BASE_DIR'] = BASE_DIR

# 切到 exe 所在目录，确保相对路径正确
os.chdir(BASE_DIR)

try:
    from app import app, init_db

    # 设置模板路径
    app.template_folder = os.path.join(BUNDLE_DIR, 'templates')

    init_db()
    print(f'服务启动: http://127.0.0.1:8080')
    print(f'按 Ctrl+C 停止')
    app.run(host='0.0.0.0', port=8080, threaded=True)
except Exception:
    err_log = os.path.join(BASE_DIR, 'error.log')
    with open(err_log, 'w', encoding='utf-8') as f:
        traceback.print_exc(file=f)
    print(f'启动失败，错误已写入 {err_log}')
    input('按 Enter 退出...')
