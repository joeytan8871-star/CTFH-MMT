#!/usr/bin/env python3
"""
采集87家门店汇总营业额 - 使用已登录会话版

使用方法：
1. 首次运行：python open_browser.py，手动完成登录
2. 之后运行：python collect_summary.py，会自动使用已登录的会话
"""

import os
import json, time, os, openpyxl
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options
from urllib.parse import urlparse, parse_qs

# ============ 配置区 ============
LOGIN_URL = "https://ypt.mmt2025.cn/wsy_user/web/index.php?m=login&a=login&customer_id=czo0OiI5NTIwIjs&return_page=https%3A%2F%2Fypt.mmt2025.cn%2Fshop_league%2Fweb%2Findex.php%3Fm%3Dstore%26a%3Dindex%26customer_id%3Dczo0OiI5NTIwIjs"
PHONE = os.getenv("CTFH_MMT_PHONE")
PASSWORD = os.getenv("CTFH_MMT_PASSWORD")
if not PHONE or not PASSWORD:
    raise RuntimeError("Missing required environment variables: CTFH_MMT_PHONE and CTFH_MMT_PASSWORD")
STORE_LIST_FILE = "用户上传_门店营业额_store_list_full.json"
OUTPUT_DIR = "."
STORE_PAGE_URL = "https://ypt.mmt2025.cn/shop_league/web/index.php?m=store&a=index&customer_id=czo0OiI5NTIwIjs"

# ⚠️ 汇总对应的 date_type 值（如果不对，请修改）
SUMMARY_DATE_TYPE = 0  

DATE_LABEL = "汇总"
OUTPUT_FILE = f"门店营业额_汇总_{datetime.now().strftime('%Y%m%d')}.xlsx"

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROFILE_DIR = os.path.join(SCRIPT_DIR, "edge_profile")
os.makedirs(PROFILE_DIR, exist_ok=True)

# ============ JS 工具 ============
def js_get(driver, expr):
    try:
        return driver.execute_script(f'return {expr}')
    except Exception as e:
        return None

def js_run(driver, script):
    try:
        driver.execute_script(script)
        return True
    except Exception as e:
        return False

def is_on_store_page(url):
    parsed = urlparse(url)
    params = parse_qs(parsed.query)
    return params.get('m') == ['store'] and 'shop_league' in parsed.path

# ============ 登录检查（简化版） ============
def ensure_logged_in(driver):
    """
    确保已登录。如果未登录，则尝试自动登录。
    如果自动登录失败，提示用户手动登录。
    """
    print("检查登录状态...")
    driver.get(LOGIN_URL)
    time.sleep(3)
    
    # 如果已经在门店页面，说明已登录
    if is_on_store_page(driver.current_url):
        print("✅ 已登录（使用保存的会话）")
        return True
    
    print("⚠️ 未登录，尝试自动登录...")
    print("   如果自动登录失败，请运行 python open_browser.py 手动登录一次")
    
    # 尝试自动登录
    try:
        phone_input = driver.find_element(By.CSS_SELECTOR, 'input[placeholder*="手机"]')
        phone_input.clear()
        phone_input.send_keys(PHONE)
        
        pwd_input = driver.find_element(By.CSS_SELECTOR, 'input[placeholder*="密码"]')
        pwd_input.clear()
        pwd_input.send_keys(PASSWORD)
        
        # 勾选同意
        try:
            checkbox = driver.find_element(By.CSS_SELECTOR, 'input[type="checkbox"]')
            if not checkbox.is_selected():
                driver.execute_script("arguments[0].click();", checkbox)
        except:
            pass
        
        # 点击登录
        btn = driver.find_element(By.CSS_SELECTOR, '.com-pay-btn')
        driver.execute_script("arguments[0].click();", btn)
        
        # 等待登录完成
        for i in range(15):
            time.sleep(1)
            if is_on_store_page(driver.current_url):
                print("✅ 登录成功！")
                return True
    except Exception as e:
        print(f"❌ 自动登录失败: {e}")
        print("请运行 python open_browser.py 手动登录一次")
        return False
    
    print("❌ 登录失败")
    print("请运行 python open_browser.py 手动登录一次")
    return False

# ============ 核心：为当前门店设置日期为汇总 ============
def set_current_store_to_summary(driver, store_name):
    """切换到某门店后，把它的日期设为汇总再读数"""
    
    # 设置 date_type = 汇总对应的值
    js_run(driver, f"app.date_type = {SUMMARY_DATE_TYPE};")
    
    # 展开日期下拉
    js_run(driver, "var btn = document.querySelector('.time'); if (btn) btn.click();")
    time.sleep(1.5)
    
    # 点"确定"按钮
    js_run(driver, """
        var items = document.querySelectorAll('div, button, a, span');
        for (var i = 0; i < items.length; i++) {
            if (items[i].textContent.trim() === '确定' && items[i].offsetParent !== null) {
                items[i].click(); break;
            }
        }
    """)
    time.sleep(4)
    
    # 读营业额
    output = js_get(driver, 'app.totalprice')
    try:
        rev = float(output) if output else 0
    except:
        rev = 0
    return rev

# ============ 数据采集 ============
def collect_stores(driver):
    store_file = os.path.join(SCRIPT_DIR, STORE_LIST_FILE)
    with open(store_file, "r", encoding="utf-8") as f:
        stores = json.load(f)
    print(f"门店总数: {len(stores)}")
    print(f"使用 date_type = {SUMMARY_DATE_TYPE} (汇总)")
    
    # 跳转到门店页面
    driver.get(STORE_PAGE_URL)
    time.sleep(3)
    
    results = []
    for i, store in enumerate(stores):
        sid = store["id"]
        sname = store.get("name", "")
        
        # 切换门店
        print(f"[{i+1}/{len(stores)}] 切换门店: {sname}")
        js_run(driver, f'app.choose_store_auth("{sid}")')
        time.sleep(2)
        
        # 设置日期为汇总并读数
        rev = set_current_store_to_summary(driver, sname)
        
        results.append([DATE_LABEL, sname, rev])
        print(f"  营业额: {rev}元")
        
        # 每10家保存一次进度
        if (i + 1) % 10 == 0:
            progress_file = os.path.join(OUTPUT_DIR, "progress_summary.json")
            with open(progress_file, "w", encoding="utf-8") as f:
                json.dump(results, f, ensure_ascii=False, indent=2)
            print(f"  ** 已保存进度: {i+1}/{len(stores)} **")
    
    return results

def save_excel(results):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["类型", "门店名称", "汇总营业额"])
    for row in results:
        ws.append(row)
    total = sum(r[2] for r in results)
    ws.append(["", "合计", round(total, 2)])
    output_path = os.path.join(OUTPUT_DIR, OUTPUT_FILE)
    wb.save(output_path)
    print(f"\n完成！共{len(results)}家")
    print(f"总营业额: {total:.2f}元")
    print(f"Excel已保存: {output_path}")

def main():
    print("启动Edge浏览器...")
    options = Options()
    options.add_argument(f'--user-data-dir={PROFILE_DIR}')
    options.add_argument('--disable-features=InterestFeedContentSuggestions')
    options.add_argument('--disable-features=EdgeReadingList')
    
    service = Service(os.path.join(SCRIPT_DIR, "msedgedriver.exe"))
    driver = webdriver.Edge(service=service, options=options)
    driver.set_page_load_timeout(60)
    
    try:
        if not ensure_logged_in(driver):
            print("登录失败，程序退出")
            return
        results = collect_stores(driver)
        save_excel(results)
    finally:
        driver.quit()
        print("脚本浏览器已关闭")

if __name__ == "__main__":
    main()
