import os
import time
import glob
import requests
import re  # <--- 引入正则表达式库
from PIL import Image
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.keys import Keys  # <--- 记得在头部导入这个
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from pptx import Presentation
from pptx.util import Inches, Emu

# ================= 配置区域 =================
WEBPAGE_URL = 'https://mooc1.chaoxing.com/mooc-ans/knowledge/cards?clazzid=127955538&courseid=219529049&knowledgeid=901728795'  # <--- 替换这里
DOWNLOAD_DIR = 'images'
OUTPUT_PPT = (input("final") + ".pptx")
DRIVER_PATH = './msedgedriver.exe'


def setup_edge_driver():
    options = Options()
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--window-size=1920,1080")

    # 伪装头（保持你之前的设置）
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/143.0.0.0 Safari/537.36 Edg/143.0.0.0")

    # 去除自动化特征
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option('useAutomationExtension', False)

    # ============================================================
    # 👇👇👇 核心修改在这里 👇👇👇
    # ============================================================

    # 1. 设置用户数据目录 (注意：要把下面的路径换成你第一步里找到的路径，去掉最后的 \Default)
    # 注意：如果路径里有中文，前面记得加 r，例如 r"C:\Users\张三\..."
    user_data_dir = r"C:\Users\G-27\AppData\Local\Microsoft\Edge\User Data"
    options.add_argument(f"--user-data-dir={user_data_dir}")

    # 2. 设置具体的配置文件名 (通常是 Default 或 Profile 1，看你第一步路径的最后一部分)
    options.add_argument("--profile-directory=Default")

    # ============================================================

    if not os.path.exists(DRIVER_PATH):
        print(f"错误：找不到驱动文件 {DRIVER_PATH}")
        exit()

    service = Service(executable_path=DRIVER_PATH)
    driver = webdriver.Edge(service=service, options=options)

    # 再次去特征
    driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
        "source": """
            Object.defineProperty(navigator, 'webdriver', {
                get: () => undefined
            })
        """
    })

    return driver


def bypass_login_barrier(driver):
    """
    自动突破登录卡顿：
    1. 模拟敲回车
    2. 如果还在登录页，强制刷新
    """
    print("尝试突破登录确认页...")
    time.sleep(2)  # 等网页反应一下

    try:
        # 方法一：向页面发送“回车”键
        # 既然你说敲回车有用，我们就对着网页身体(body)猛敲一下回车
        driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.ENTER)
        print(" 已发送回车键...")
        time.sleep(2)

        # 方法二：有时候回车不管用，必须点击页面任意位置
        # 这里模拟在屏幕中间点一下
        action = ActionChains(driver)
        action.move_by_offset(100, 100).click().perform()

        # 方法三：检查 URL 是否还在登录页
        # 如果 URL 里还包含 'login' 字样，说明没进去，尝试再次访问目标网址（相当于刷新）
        current_url = driver.current_url
        if "login" in current_url or "signin" in current_url:
            print(f" 还在登录页 ({current_url})，尝试强制跳转目标页...")
            driver.get(WEBPAGE_URL)  # 再次访问目标网址
            time.sleep(3)
        else:
            print("似乎已成功进入内容页！")

    except Exception as e:
        print(f"   突破尝试中的小错误 (不影响继续): {e}")


def get_image_urls_recursive(driver):
    """
    【终极递归版】
    不管藏在第几层 iframe，都能把它挖出来。
    """
    print('启动全深度递归搜索...')
    valid_urls = []
    seen = set()
    pattern = re.compile(r'\d+')  # 依然沿用你的文件名数字过滤逻辑

    def _recursive_search(current_depth):
        # --- 1. 先在当前这一层找图 ---
        try:
            imgs = driver.find_elements(By.TAG_NAME, 'img')
            count_in_this_layer = 0

            for img in imgs:
                # 兼容 src 和 data-src
                src = img.get_attribute('data-src') or img.get_attribute('src')

                if src and src.startswith('http'):
                    # 检查文件名是否带数字
                    if pattern.search(src.split('/')[-1]):
                        if src not in seen:
                            seen.add(src)
                            valid_urls.append(src)
                            count_in_this_layer += 1

            if count_in_this_layer > 0:
                print(f"[第 {current_depth} 层] 发现 {count_in_this_layer} 张疑似正文图片...")
        except Exception as e:
            print(f"[第 {current_depth} 层] 读取图片出错 (非致命): {e}")

        # --- 2. 寻找当前层有没有子 iframe ---
        try:
            iframes = driver.find_elements(By.TAG_NAME, 'iframe')
            if len(iframes) > 0:
                print(f"[第 {current_depth} 层] 发现 {len(iframes)} 个子窗口，准备下潜...")

            # 必须使用索引遍历，因为切换 frame 后，原本的元素引用会失效（StaleElement）
            for i in range(len(iframes)):
                try:
                    # 重新获取当前层的 iframe 列表（这一步至关重要！）
                    # 因为从下一层回来后，页面状态变了，旧的变量不能用了
                    current_frames = driver.find_elements(By.TAG_NAME, 'iframe')

                    # 钻进去！
                    driver.switch_to.frame(current_frames[i])

                    # 递归调用自己，深度+1
                    _recursive_search(current_depth + 1)

                    # 搜完这一层，必须退回上一层（父级）
                    driver.switch_to.parent_frame()

                except Exception as e:
                    print(f"无法进入第 {current_depth} 层的子窗口 {i}: {e}")
                    # 尝试强制复位到父级，防止卡死在底层
                    driver.switch_to.parent_frame()

        except Exception as e:
            print(f"[第 {current_depth} 层] 遍历 iframe 出错: {e}")

    # --- 开始执行 ---
    # 确保从最外层开始
    driver.switch_to.default_content()
    _recursive_search(0)

    print(f'全深度搜索结束！共找到 {len(valid_urls)} 张有效链接')
    return valid_urls


def download_images_fast(urls):
    """
    【极速下载】不再量像素，直接保存
    """
    if not os.path.exists(DOWNLOAD_DIR):
        os.makedirs(DOWNLOAD_DIR)

    # 为了防止文件名乱序（比如1, 10, 2...），我们这里重新按顺序命名
    # 假设传入的 urls 列表顺序就是网页原本的顺序

    headers = {'User-Agent': 'Mozilla/5.0'}
    print(" 开始极速下载...")

    for idx, url in enumerate(urls):
        try:
            # 文件名强制重命名为 page_1, page_2... 保证顺序绝对正确
            save_name = f'page_{idx + 1}.png'
            save_path = os.path.join(DOWNLOAD_DIR, save_name)

            # 如果已经存在就不下了
            if os.path.exists(save_path): continue

            response = requests.get(url, headers=headers, timeout=10)
            if response.status_code == 200:
                with open(save_path, 'wb') as f:
                    f.write(response.content)
                print(f'已下载: {save_name}')
            else:
                print(f'下载失败: {url}')

            time.sleep(0.2)  # 极短的防封延时

        except Exception as e:
            print(f'   错误: {e}')


def create_ppt_perfect_fit():
    print(" 生成PPT...")
    # 按数字排序读取
    image_files = sorted(glob.glob(os.path.join(DOWNLOAD_DIR, 'page_*.png')),
                         key=lambda x: int(os.path.basename(x).split('_')[1].split('.')[0]))

    if not image_files:
        print(" 没图，无法生成。")
        return

    prs = Presentation()

    # 读取第一张图定尺寸
    try:
        with Image.open(image_files[0]) as img:
            width_px, height_px = img.size

        base_width = Inches(10)
        aspect_ratio = height_px / width_px
        prs.slide_width = int(base_width)
        prs.slide_height = int(base_width * aspect_ratio)
    except Exception as e:
        print(f"读取图片尺寸失败，使用默认尺寸: {e}")

    for img_file in image_files:
        try:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            slide.shapes.add_picture(img_file, Emu(0), Emu(0), width=prs.slide_width, height=prs.slide_height)
        except:
            pass

    prs.save(OUTPUT_PPT)
    print(f' 全部完成！文件：{OUTPUT_PPT}')


# ==========================================
# 修改 main 函数的调用顺序
# ==========================================
def main():
    driver = setup_edge_driver()
    try:
        print(f"正在打开页面: {WEBPAGE_URL}")
        driver.get(WEBPAGE_URL)

        # 尝试过登录
        bypass_login_barrier(driver)

        # 既然是 iframe 嵌套，通常无需滚动，但需要等待 JS 加载出框架
        print("等待页面框架加载 (8秒)...")
        time.sleep(8)

        # 使用终极递归函数
        urls = get_image_urls_recursive(driver)

    finally:
        driver.quit()

    if urls:
        download_images_fast(urls)
        create_ppt_perfect_fit()
    else:
        print("依然没找到。如果还是0张，可能需要检查：")
        print("1. 登录 Cookie 是否过期？")
        print("2. 图片是不是 Canvas 画出来的而不是 img 标签？(F12 确认一下)")


if __name__ == '__main__':
    main()