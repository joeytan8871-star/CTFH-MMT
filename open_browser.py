#!/usr/bin/env python3
"""辅助脚本：打开Edge浏览器并等待手动登录"""
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options
import os, time

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROFILE_DIR = os.path.join(SCRIPT_DIR, "edge_profile")
os.makedirs(PROFILE_DIR, exist_ok=True)

print("启动Edge浏览器...")
print(f"用户数据目录: {PROFILE_DIR}")
print("\n请在浏览器中手动完成登录：")
print("1. 填写手机号")
print("2. 填写密码")
print("3. 勾选'我已阅读并同意《用户协议》和《隐私政策》'")
print("4. 点击登录按钮")
print("\n登录成功后，脚本会自动检测并提示您。")
print("登录完成后，关闭浏览器即可。")
print("之后运行 collect_summary.py 会自动使用此登录状态。\n")

options = Options()
options.add_argument(f'--user-data-dir={PROFILE_DIR}')
options.add_argument('--disable-features=InterestFeedContentSuggestions')
options.add_argument('--disable-features=EdgeReadingList')

service = Service(os.path.join(SCRIPT_DIR, "msedgedriver.exe"))
driver = webdriver.Edge(service=service, options=options)

try:
    # 打开登录页面
    login_url = "https://ypt.mmt2025.cn/wsy_user/web/index.php?m=login&a=login&customer_id=czo0OiI5NTIwIjs&return_page=https%3A%2F%2Fypt.mmt2025.cn%2Fshop_league%2Fweb%2Findex.php%3Fm%3Dstore%26a%3Dindex%26customer_id%3Dczo0OiI5NTIwIjs"
    driver.get(login_url)
    
    # 等待用户手动登录
    print("浏览器已打开，请手动登录...")
    
    # 循环检查是否登录成功
    while True:
        time.sleep(3)
        current_url = driver.current_url
        print(f"当前URL: {current_url}")
        
        # 检查是否跳转到门店页面（登录成功）
        if 'shop_league' in current_url and 'store' in current_url:
            print("\n✅ 检测到登录成功！")
            print("请关闭浏览器，然后运行 collect_summary.py")
            break
        
        # 检查用户是否关闭了浏览器
        try:
            _ = driver.window_handles
        except:
            print("\n浏览器已关闭，脚本退出。")
            break

except KeyboardInterrupt:
    print("\n用户中断")
finally:
    try:
        driver.quit()
    except:
        pass
    print("脚本结束")
