import pandas as pd
from pywinauto import Application
#from pywinauto.timings import Timings
#import pywinauto.keyboard
import time




        # 主连接窗口操作


def connect_single_server(server, username, password):
    #Timings.fast()
    try:
        app = Application('uia').start(r'mstsc.exe')
        win = app.window(title_re='远程桌面连接')
        win.child_window(title="显示选项(O)", control_type="Button").click()
        win.child_window(title="计算机(C):", control_type="Edit").set_edit_text(server)
        win.child_window(title="用户名:", control_type="Edit").wait('visible', timeout=3)
        try:
            win.child_window(title="用户名:", control_type="Edit").set_edit_text(username)
            win.child_window(title="连接(N)", control_type="Button").click()
        except:  
            print('使用保存过的凭据')
            win.child_window(title="连接(N)", control_type="Button").click()
            exit()

        try:
            win.child_window(title="", control_type="Edit").wait('visible', timeout=5)
            print("弹出密码框")
        except:
            print("没有弹出密码框")
            exit()
       
        # 处理安全验证窗口
        #time.sleep(5)
        app['远程桌面连接'].child_window(title="", control_type="Edit").set_edit_text(password)
        app['远程桌面连接'].child_window(title="确定", control_type="Button").click()
        #pywinauto.keyboard.send_keys(password)
        #pywinauto.keyboard.send_keys('{ENTER}')
        print("program end！")
        exit()
        #print(company)

            
    except Exception as e:
        print(f"发生错误：{str(e)}")
        exit()

if __name__ == "__main__":
    # 测试单条连接
    connect_single_server('test-server', 'admin', 'password')