#!/usr/bin/env python3
"""采集87家门店指定日期营业额 - 每店独立设置日期版"""
import os
import json, time, os, openpyxl
from datetime import datetime, timedelta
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

# 动态计算昨天的日期
YESTERDAY = datetime.now() - timedelta(days=1)
DATE_LABEL = f"{YESTERDAY.month}月{YESTERDAY.day}日"
OUTPUT_FILE = f"门店营业额_{YESTERDAY.strftime('%Y%m%d')}.xlsx"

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

# ============ 登录 ============
def login_or_wait(driver):
    print("正在打开登录页面...")
    driver.get(LOGIN_URL)
    time.sleep(4)
    print(f"当前URL: {driver.current_url}")

    if is_on_store_page(driver.current_url):
        print("✅ 已登录，跳过登录")
        return True

    try:
        phone_input = driver.find_element(By.CSS_SELECTOR, 'input[placeholder*="手机"]')
        phone_input.clear()
        phone_input.send_keys(PHONE)
        print("  ✅ 已填写手机号")
    except Exception as e:
        print(f"  ❌ 找不到手机号输入框: {e}")
        return False

    try:
        pwd_input = driver.find_element(By.CSS_SELECTOR, 'input[placeholder*="密码"]')
        pwd_input.clear()
        pwd_input.send_keys(PASSWORD)
        print("  ✅ 已填写密码")
    except Exception as e:
        print(f"  ❌ 找不到密码输入框: {e}")
        return False

    js_run(driver, """
        var els = document.querySelectorAll('label, span, div');
        for (var el of els) {
            if (el.textContent.includes('我已阅读') && el.textContent.includes('协议')) {
                el.click(); break;
            }
        }
    """)

    try:
        btn = driver.find_element(By.CSS_SELECTOR, '.com-pay-btn')
        driver.execute_script("arguments[0].click();", btn)
        print("  ✅ 已点击登录按钮")
    except:
        try:
            btn = driver.find_element(By.CSS_SELECTOR, 'button')
            btn.click()
            print("  ✅ 已点击登录按钮")
        except Exception as e:
            print(f"  ❌ 找不到登录按钮: {e}")
            return False

    print("等待登录完成...")
    time.sleep(8)
    driver.get(STORE_PAGE_URL)
    time.sleep(5)

    if is_on_store_page(driver.current_url):
        print("✅ 登录成功！")
        return True
    else:
        print(f"❌ 登录失败，当前: {driver.current_url}")
        return False

# ============ 核心：为当前门店设置日期 ============
def set_current_store_to_yesterday(driver, store_name):
    """切换到某门店后，把它的日期设为昨天再读数"""

    # 1. 设置 date_type = 4 (昨天)
    js_run(driver, "app.date_type = 4;")

    # 2. 展开日期下拉
    js_run(driver, "var btn = document.querySelector('.time'); if (btn) btn.click();")
    time.sleep(1.5)

    # 3. 显示输入框并填日期
    date_str = YESTERDAY.strftime('%Y-%m-%d')
    js_run(driver, f"""
        var cs = document.getElementById('customstart');
        var ce = document.getElementById('customend');
        if (cs) {{ cs.style.display = 'block'; cs.style.visibility = 'visible'; cs.value = '{date_str}'; }}
        if (ce) {{ ce.style.display = 'block'; ce.style.visibility = 'visible'; ce.value = '{date_str}'; }}
    """)
    time.sleep(0.5)

    # 4. 点"确定"按钮
    js_run(driver, """
        var items = document.querySelectorAll('div, button, a, span');
        for (var i = 0; i < items.length; i++) {
            if (items[i].textContent.trim() === '确定' && items[i].offsetParent !== null) {
                items[i].click(); break;
            }
        }
    """)
    time.sleep(4)

    # 5. 读营业额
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

    results = []
    for i, store in enumerate(stores):
        sid = store["id"]
        sname = store.get("name", "")

        # a) 切换门店
        js_run(driver, f'app.choose_store_auth("{sid}")')
        time.sleep(2)

        # b) 为这家店设置日期到昨天并读数
        rev = set_current_store_to_yesterday(driver, sname)

        results.append([DATE_LABEL, sname, rev])
        print(f"[{i+1}/{len(stores)}] {sname}: {rev}元")

        if (i + 1) % 10 == 0:
            progress_file = os.path.join(OUTPUT_DIR, "progress.json")
            with open(progress_file, "w", encoding="utf-8") as f:
                json.dump(results, f, ensure_ascii=False, indent=2)
            print(f"  ** 已保存进度: {i+1}/{len(stores)} **")

    return results

def save_excel(results):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["日期", "门店名称", "营业额"])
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
    service = Service(os.path.join(SCRIPT_DIR, "msedgedriver.exe"))
    driver = webdriver.Edge(service=service, options=options)
    driver.set_page_load_timeout(60)

    try:
        if not login_or_wait(driver):
            print("登录失败，程序退出")
            return
        results = collect_stores(driver)
        save_excel(results)
    finally:
        driver.quit()
        print("脚本浏览器已关闭")

if __name__ == "__main__":
    main()
