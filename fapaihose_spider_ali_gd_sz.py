import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys

# 登录信息（如有密码则改写此处并加密处理，若用扫码登录则需手动扫码）
ALI_ZICHAN_LOGIN_URL = "https://passport.aliyun.com/login.htm"
ALI_ZICHAN_FAPAI_URL = "https://sf.taobao.com/court_list.htm"

# 目标区域
PROVINCE = '广东省'
CITY = '深圳市'

def init_driver():
    # 配置无头浏览器
    chrome_options = Options()
    # chrome_options.add_argument('--headless') # 调试时可以先注释掉无头
    chrome_options.add_argument('--disable-gpu')
    driver = webdriver.Chrome(options=chrome_options)
    driver.implicitly_wait(10)
    return driver

def login(driver):
    driver.get("https://sf.taobao.com/")
    time.sleep(3)
    # 通常需要手动扫码，等待用户操作
    print("请在30秒内完成扫码登录")
    time.sleep(30)

def search_gd_sz(driver):
    # 进入法院拍页面，自动选择「广东」「深圳」
    driver.get("https://sf.taobao.com/court_list.htm")
    time.sleep(3)
    # 选择区域
    # 具体DOM请f12查找并完善下两行
    driver.find_element(By.LINK_TEXT, '广东').click()
    time.sleep(1)
    driver.find_element(By.LINK_TEXT, '深圳').click()
    time.sleep(3)

def get_info_of_page(driver):
    results = []
    itemlist = driver.find_elements(By.CSS_SELECTOR, ".sf-item-list .sf-item")
    for item in itemlist:
        try:
            title_elem = item.find_element(By.CSS_SELECTOR, ".title")          
            title = title_elem.text
            url = title_elem.get_attribute("href")
            court = item.find_element(By.CSS_SELECTOR, ".court-name").text if item.find_elements(By.CSS_SELECTOR, ".court-name") else ""
            # ...下方可按需补充其他字段提取规则
            info = {
                "title": title,
                "url": url,
                "court": court,
            }
            # 点击进入详情页获取更多细节
            driver.execute_script("window.open(arguments[0])", url)
            driver.switch_to.window(driver.window_handles[-1])
            time.sleep(2)
            # 提取详细字段（需F12定位具体DOM，以下为演示）
            try:
                case_number = driver.find_element(By.XPATH, "//div[contains(text(),'案号')]/following-sibling::div").text
            except: case_number = ""
            # 其它字段...被执行人、债权人、拍卖标的、地址、面积、评估、询价、拍卖阶段、起拍价及时间 ...
            # 是否有抵押信息
            try:
                mortgage_info = "有" if "抵押" in driver.page_source else "无"
            except: mortgage_info = "未知"
            info.update({
                "case_number": case_number,
                "mortgage_info": mortgage_info
                # ... 其它信息以键值对加入
            })
            driver.close()
            driver.switch_to.window(driver.window_handles[0])
            results.append(info)
        except Exception as e:
            print("采集条目失败", e)
    return results

def main():
    driver = init_driver()
    login(driver)
    search_gd_sz(driver)

    all_results = []
    page = 1
    while True:
        print(f"采集第{page}页数据")
        page_results = get_info_of_page(driver)
        all_results.extend(page_results)
        # 翻页逻辑（F12定位「下一页」按钮并完善下面CSS）
        try:
            next_btn = driver.find_element(By.CSS_SELECTOR, ".pagination-next")
            if "disabled" in next_btn.get_attribute("class"):
                break
            next_btn.click()
            time.sleep(3)
            page += 1
        except Exception as e:
            print("翻页失败/已到末页:", e)
            break

    driver.quit()
    # 导出Excel
    df = pd.DataFrame(all_results)
    df.to_excel("阿里法拍房_深圳_情报采集.xlsx", index=False, encoding="utf-8-sig")
    print("采集完成，结果已保存Excel！")

if __name__ == "__main__":
    main()