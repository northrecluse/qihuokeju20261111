import argparse
from datetime import datetime, timedelta
import json
import math
import os
import random
import re
import time
import urllib.parse
from zoneinfo import ZoneInfo

import chinese_calendar as chinesecalendar
import ddddocr
import openpyxl
from openpyxl.styles import Alignment
import pandas as pd
from playwright.sync_api import sync_playwright

# 固定基于当前脚本所在目录保存所有本地文件，防止相对路径错乱
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
COOKIE_FILE = os.path.join(BASE_DIR, 'cookies.json')
OUTPUT_ROOT = os.path.join(BASE_DIR, '龙虎榜数据_长期历史汇总')
LISTING_DATES_FILE = os.path.join(BASE_DIR, 'variety_listing_dates.json')
CHECKPOINT_FILE = os.path.join(OUTPUT_ROOT, 'fetch_checkpoint.json')

# 默认单次最大运行时间：3 小时（留 10 分钟余量用于保存进度与云端 git push）
DEFAULT_MAX_RUN_SECONDS = 3 * 3600 - 10 * 60

# 每抓取多少个品种刷新一次当日 Excel（单日结束/中断/超时也会强制刷新）
EXCEL_FLUSH_INTERVAL = 5


def is_ci_env():
    return (
        os.environ.get('GITHUB_ACTIONS', '').lower() == 'true'
        or os.environ.get('CI', '').lower() == 'true'
    )


def get_beijing_now():
    return datetime.now(ZoneInfo('Asia/Shanghai'))


def get_current_time_str():
    return get_beijing_now().strftime('%Y-%m-%d %H:%M:%S')


def get_beijing_today_yyyymmdd():
    return get_beijing_now().strftime('%Y%m%d')


def atomic_write_json(file_path, data):
    """原子化写入 JSON 文件，防止中断导致文件损坏"""
    parent_dir = os.path.dirname(file_path)
    if parent_dir and not os.path.exists(parent_dir):
        os.makedirs(parent_dir, exist_ok=True)
    tmp_file = f'{file_path}.{os.getpid()}.tmp'
    try:
        with open(tmp_file, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2, sort_keys=True)
        os.replace(tmp_file, file_path)
    except Exception as e:
        print(f'[{get_current_time_str()}] ⚠️ 写入 JSON 异常 ({file_path}): {e}')
        if os.path.exists(tmp_file):
            try:
                os.remove(tmp_file)
            except Exception:
                pass


def restore_cookies_from_env():
    """若云端注入了 QHKCH_COOKIES_JSON 且本地无 cookies.json，则恢复"""
    if os.path.exists(COOKIE_FILE):
        return
    raw_cookies = os.environ.get('QHKCH_COOKIES_JSON', '').strip()
    if not raw_cookies:
        return
    try:
        parsed = json.loads(raw_cookies)
        if isinstance(parsed, list):
            with open(COOKIE_FILE, 'w', encoding='utf-8') as f:
                json.dump(parsed, f, ensure_ascii=False, indent=2)
            print(f'[{get_current_time_str()}] 🍪 已从环境变量恢复 cookies.json')
    except Exception as e:
        print(f'[{get_current_time_str()}] ⚠️ 恢复环境变量 Cookie 失败: {e}')


def load_checkpoint():
    """加载断点续传账本: { "YYYY-MM-DD": { "品种/代码": "has_data" | "no_data" | "unlisted" } }"""
    if os.path.exists(CHECKPOINT_FILE):
        try:
            with open(CHECKPOINT_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if isinstance(data, dict):
                return data
        except Exception as e:
            print(f'[{get_current_time_str()}] ⚠️ 读取断点账本异常: {e}')
    return {}


def save_checkpoint(checkpoint):
    atomic_write_json(CHECKPOINT_FILE, checkpoint)


def get_trade_days_in_range(start_str, end_str):
    try:
        start_date = datetime.strptime(start_str.strip(), '%Y%m%d')
        end_date = datetime.strptime(end_str.strip(), '%Y%m%d')

        trade_days = []
        curr = start_date
        while curr <= end_date:
            if chinesecalendar.is_workday(curr) and curr.weekday() < 5:
                trade_days.append(curr.strftime('%Y-%m-%d'))
            curr += timedelta(days=1)

        return sorted(trade_days)
    except Exception as e:
        print(f'[{get_current_time_str()}] ❌ 日期范围解析异常 ({e})')
        return []


def input_with_timeout(prompt, timeout=10):
    import sys
    import threading

    if is_ci_env() or not sys.stdin or not sys.stdin.isatty():
        print(
            f'[{get_current_time_str()}] ℹ️ 非交互环境，跳过终端输入，使用默认范围 (20240101-最新)！'
        )
        return None

    print(f'[{get_current_time_str()}] {prompt}', end='', flush=True)
    user_input = [None]

    def target():
        try:
            user_input[0] = sys.stdin.readline().strip()
        except Exception:
            pass

    thread = threading.Thread(target=target)
    thread.daemon = True
    thread.start()

    for i in range(timeout, 0, -1):
        if not thread.is_alive():
            break
        print(
            f'\r[{get_current_time_str()}] {prompt} (剩余 {i} 秒): ',
            end='',
            flush=True,
        )
        time.sleep(1)

    print()
    if thread.is_alive():
        print(
            f'[{get_current_time_str()}] ⌛ 输入超时，将自动使用默认长期范围 (2024.1.1 - 最新)！'
        )
        return None

    return user_input[0] if user_input[0] else None


def parse_net_position(val_str):
    if not val_str or not isinstance(val_str, str):
        return 0

    clean_str = re.sub(r'[^\d.-]', '', val_str.replace(',', ''))
    try:
        num = float(clean_str)
    except ValueError:
        num = 0.0

    if '空' in val_str:
        return -abs(num)
    elif '多' in val_str:
        return abs(num)
    return num


def parse_change_val(val_str):
    if not val_str or not isinstance(val_str, str):
        return 0.0
    clean_str = re.sub(r'[^\d.-]', '', val_str.replace(',', ''))
    try:
        return float(clean_str)
    except ValueError:
        return 0.0


def check_company_match(seat_name, target_companies):
    for company in target_companies:
        if company in seat_name:
            return True
    return False


# ==================== 拟人化防检测模块 ====================


def apply_stealth_scripts(context):
    """注入浏览器指纹伪装脚本，屏蔽自动化特征"""
    stealth_js = """
    Object.defineProperty(navigator, 'webdriver', {
        get: () => undefined,
        configurable: true
    });

    window.chrome = {
        runtime: {},
        loadTimes: function() {},
        csi: function() {},
        app: {}
    };

    Object.defineProperty(navigator, 'plugins', {
        get: () => [
            { name: 'Chrome PDF Plugin', filename: 'internal-pdf-viewer' },
            { name: 'Chrome PDF Viewer', filename: 'mhjfbmdgcfjbbpaeojofohoefgiehjai' },
            { name: 'Native Client', filename: 'internal-nacl-plugin' }
        ]
    });
    Object.defineProperty(navigator, 'languages', {
        get: () => ['zh-CN', 'zh', 'en']
    });

    const originalQuery = window.navigator.permissions.query;
    window.navigator.permissions.query = (parameters) => (
        parameters.name === 'notifications' ?
            Promise.resolve({ state: Notification.permission }) :
            originalQuery(parameters)
    );

    const getParameter = WebGLRenderingContext.prototype.getParameter;
    WebGLRenderingContext.prototype.getParameter = function(parameter) {
        if (parameter === 37445) return 'Intel Inc.';
        if (parameter === 37446) return 'Intel(R) Iris(R) Xe Graphics';
        return getParameter.apply(this, arguments);
    };
    """
    context.add_init_script(stealth_js)


def simulate_human_behavior(page):
    """模拟真实人类浏览页面时的鼠标微移动与滚动"""
    try:
        viewport = page.viewport_size or {'width': 1440, 'height': 900}
        w, h = viewport['width'], viewport['height']

        start_x = random.randint(200, max(250, w // 2))
        start_y = random.randint(150, max(200, h // 2))
        target_x = random.randint(300, max(350, w - 200))
        target_y = random.randint(200, max(250, h - 200))

        steps = random.randint(6, 12)
        for i in range(1, steps + 1):
            progress = i / steps
            offset_x = math.sin(progress * math.pi) * random.randint(-25, 25)
            offset_y = math.cos(progress * math.pi) * random.randint(-15, 15)
            curr_x = int(start_x + (target_x - start_x) * progress + offset_x)
            curr_y = int(start_y + (target_y - start_y) * progress + offset_y)
            page.mouse.move(max(10, min(w - 10, curr_x)), max(10, min(h - 10, curr_y)))
            time.sleep(random.uniform(0.02, 0.06))

        scroll_down = random.randint(250, 550)
        page.mouse.wheel(0, scroll_down)
        time.sleep(random.uniform(0.4, 0.9))

        if random.random() < 0.45:
            page.mouse.wheel(0, -random.randint(100, 300))
            time.sleep(random.uniform(0.2, 0.5))
    except Exception:
        pass


def human_type(locator, text):
    """模拟人工逐字敲击键盘（带随机间隔）"""
    locator.click()
    locator.fill('')
    for char in text:
        locator.type(char, delay=random.randint(45, 130))
    locator.dispatch_event('input')


# ==================== 页面导航与自动登录 ====================


def safe_goto(page, url, timeout=60000, wait_until='domcontentloaded'):
    for attempt in range(1, 4):
        try:
            page.goto(url, wait_until=wait_until, timeout=timeout)
            page.wait_for_timeout(random.randint(1500, 2500))
            return True
        except Exception as e:
            print(
                f'[{get_current_time_str()}] ⚠️ 打开页面超时或异常 ({e})，正在第 {attempt} 次重试...'
            )
            page.wait_for_timeout(random.randint(2500, 4000))
    return False


def auto_login_and_close_ad(page, context, username, password):
    if os.path.exists(COOKIE_FILE):
        print(
            f'[{get_current_time_str()}] 检测到本地 Cookie 文件，正在尝试免密直接登录...'
        )
        try:
            with open(COOKIE_FILE, 'r', encoding='utf-8') as f:
                cookies = json.load(f)
            context.add_cookies(cookies)

            safe_goto(
                page,
                'https://x.qhkch.com/variety/position?variety=%E8%9E%BA%E7%BA%B9%E9%92%A2&code=all&date=2024-01-02',
            )
            page.wait_for_timeout(random.randint(3000, 4500))

            if 'login' not in page.url and 'passport' not in page.url:
                print(
                    f'[{get_current_time_str()}] 🎉 Cookie 有效！成功实现免登录直接进入系统！'
                )
                return page
            else:
                print(
                    f'[{get_current_time_str()}] ⚠️ Cookie 已失效，将转入账号密码自动登录...'
                )
        except Exception as e:
            print(f'[{get_current_time_str()}] ⚠️ Cookie 加载异常: {e}')

    if not username or not password:
        if is_ci_env():
            print(
                f'[{get_current_time_str()}] ❌ 云端未配置 QHKCH_USER / QHKCH_PWD 且 Cookie 无效，无法交互登录！'
            )
            return None
        print(f'[{get_current_time_str()}] 🔑 未检测到有效 Cookie，请输入奇货可查登录凭据：')
        username = input('请输入账号(手机号): ').strip()
        password = input('请输入密码: ').strip()

    print(f'[{get_current_time_str()}] 正在打开登录页面...')
    login_url = 'https://passport.qhkch.com/login?continuation_id=qhkch_authz_2HgWV1yGs3Ryw3-l_swF2Vj3RWleWNm99eSWKZupzlc'
    if not safe_goto(page, login_url):
        return None

    ocr = ddddocr.DdddOcr(show_ad=False)
    for attempt in range(1, 11):
        try:
            print(f'\n[{get_current_time_str()}] --- 第 {attempt} 次尝试登录 ---')
            page.wait_for_selector(
                'input:not([type="hidden"]):not([type="password"])',
                timeout=15000,
            )

            user_locator = page.locator(
                'input:not([type="hidden"]):not([type="password"])'
            ).first
            pwd_locator = page.locator('input[type="password"]').first

            human_type(user_locator, username)
            time.sleep(random.uniform(0.3, 0.7))
            human_type(pwd_locator, password)
            time.sleep(random.uniform(0.3, 0.7))

            captcha_locator = page.locator(
                "img[src*='captcha'], img[class*='code'], .el-input + img, canvas, form img"
            ).first
            captcha_bytes = captcha_locator.screenshot()
            captcha_code = ocr.classification(captcha_bytes)
            print(
                f'[{get_current_time_str()}] -> 【ddddocr】识别验证码结果: {captcha_code}'
            )

            code_locator = page.locator(
                "input[placeholder*='验证码'], input:not([type='hidden']):not([type='password'])"
            ).nth(1)
            if code_locator.count() == 0:
                code_locator = page.locator('input:not([type="hidden"])').nth(2)

            human_type(code_locator, captcha_code)
            page.wait_for_timeout(random.randint(500, 1000))

            login_btn = page.locator(
                "button:has-text('登录'), .el-button--primary, button"
            ).first
            if login_btn.count() > 0:
                login_btn.click()
            else:
                page.locator('button').last.click()

            page.wait_for_timeout(random.randint(3500, 5000))

            if (
                'Passport' in page.title()
                or page.locator("text='奇货可查'").count() > 0
            ):
                try:
                    with context.expect_page(timeout=5000) as new_page_info:
                        page.locator("text='奇货可查'").first.click()
                    page = new_page_info.value
                    page.wait_for_load_state()
                except Exception:
                    pass

            if 'login' not in page.url and 'passport' not in page.url:
                print(f'[{get_current_time_str()}] 🎉 恭喜！成功登录系统！')
                try:
                    cookies = context.cookies()
                    with open(COOKIE_FILE, 'w', encoding='utf-8') as f:
                        json.dump(cookies, f, ensure_ascii=False, indent=4)
                    print(f'[{get_current_time_str()}] 💾 新 Cookie 已保存至本地: {COOKIE_FILE}')
                except Exception:
                    pass
                return page
            else:
                captcha_locator.click()
                page.wait_for_timeout(random.randint(1200, 2000))
        except Exception as e:
            print(f'[{get_current_time_str()}] ❌ 登录异常: {e}')
            page.wait_for_timeout(1500)

    return None


# ==================== 严格“全合约”状态检测与主动切换 ====================


def inspect_and_enforce_all_contract(page, variety_kw, variety_code):
    check_res = page.evaluate(
        """
        ({ varietyKw, varietyCode }) => {
            const urlObj = new URL(window.location.href);
            const urlCode = (urlObj.searchParams.get('code') || '').toLowerCase();
            const urlVariety = decodeURIComponent(urlObj.searchParams.get('variety') || '');

            let activeContract = '';
            const activeSelectors = [
                '.el-radio-button__orig-radio:checked + .el-radio-button__inner',
                '.el-radio-button.is-active .el-radio-button__inner',
                '.el-tabs__item.is-active',
                '.el-tag.is-active',
                'button.active',
                'button.is-active',
                '.active'
            ];
            for (const sel of activeSelectors) {
                const els = document.querySelectorAll(sel);
                for (const el of els) {
                    const txt = (el.innerText || '').trim();
                    if (txt === '全合约' || /^[a-zA-Z]{1,4}\\d{3,4}$/.test(txt)) {
                        activeContract = txt;
                        break;
                    }
                }
                if (activeContract) break;
            }

            let selectContract = '';
            const selectInputs = document.querySelectorAll('input[placeholder*="合约"], .el-select input');
            for (const inp of selectInputs) {
                const val = (inp.value || '').trim();
                if (val === '全合约' || /^[a-zA-Z]{1,4}\\d{3,4}$/.test(val)) {
                    selectContract = val;
                    break;
                }
            }

            let hasAllBtn = false;
            const candidates = document.querySelectorAll('button, .el-radio-button__inner, .el-tabs__item, .el-tag, span, a');
            for (const el of candidates) {
                if ((el.innerText || '').trim() === '全合约') {
                    hasAllBtn = true;
                    break;
                }
            }

            const headerArea = document.querySelector('h1, h2, h3, .variety-title, .header, .el-breadcrumb') || document.body;
            const headerText = (headerArea.innerText || '').slice(0, 500);
            const varietyMatched = (
                urlVariety.includes(varietyKw) ||
                headerText.includes(varietyKw) ||
                (varietyCode && headerText.toUpperCase().includes(varietyCode.toUpperCase()))
            );

            return {
                urlCode,
                urlVariety,
                activeContract,
                selectContract,
                hasAllBtn,
                varietyMatched
            };
        }
        """,
        {'varietyKw': variety_kw, 'varietyCode': variety_code},
    )

    url_code = check_res.get('urlCode', '')
    active_c = check_res.get('activeContract', '')
    select_c = check_res.get('selectContract', '')
    variety_matched = check_res.get('varietyMatched', False)

    specific_contract = ''
    for candidate in (active_c, select_c):
        if candidate and re.match(r'^[a-zA-Z]{1,4}\d{3,4}$', candidate):
            specific_contract = candidate
            break

    if specific_contract and check_res.get('hasAllBtn'):
        clicked = page.evaluate("""
            () => {
                const candidates = document.querySelectorAll('button, .el-radio-button__inner, .el-tabs__item, .el-tag, span, a');
                for (const el of candidates) {
                    if ((el.innerText || '').trim() === '全合约') {
                        el.click();
                        return true;
                    }
                }
                return false;
            }
        """)
        if clicked:
            page.wait_for_timeout(random.randint(1500, 2500))
            return inspect_and_enforce_all_contract(page, variety_kw, variety_code)

    if (
        url_code == 'all'
        and not specific_contract
        and (active_c == '全合约' or select_c == '全合约' or active_c == '')
        and variety_matched
    ):
        return True, '全合约'

    detected = specific_contract or active_c or select_c or f'code={url_code}'
    return False, detected


# ==================== 品种配置、上市日期控制与增量续传 ====================


def get_configured_varieties():
    varieties_list = [
        '1000中证/IM', '20号胶/NR', '300沪深/IF', '500中证/IC', '50上证/IH',
        'PP/PP', 'PTA/TA', 'PVC/V', '三十债/TL', '不锈钢/SS',
        '丙烯/PL', '乙二醇/EG', '二债/TS', '五债/TF', '十债/T',
        '双胶纸/OP', '合成橡胶/BR', '国际铜/BC', '塑料/L', '多晶硅/PS',
        '天然橡胶/RU', '对二甲苯/PX', '尿素/UR', '工业硅/SI', '棉纱/CY',
        '棉花/CF', '棕榈油/P', '氧化铝/AO', '沥青/BU', '沪金/AU',
        '沪铅/PB', '沪铜/CU', '沪铝/AL', '沪银/AG', '沪锌/ZN',
        '沪锡/SN', '沪镍/NI', '液化气/PG', '淀粉/CS', '烧碱/SH',
        '热卷/HC', '焦炭/J', '焦煤/JM', '燃料油/FU', '玉米/C',
        '玻璃/FG', '瓶片/PR', '生猪/LH', '甲醇/MA', '白糖/SR',
        '短纤/PF', '硅铁/SF', '碳酸锂/LC', '红枣/CJ', '纯碱/SA',
        '纯苯/BZ', '纸浆/SP', '花生/PK', '苯乙烯/EB', '苹果/AP',
        '菜油/OI', '菜粕/RM', '螺纹钢/RB', '豆一/A', '豆二/B',
        '豆油/Y', '豆粕/M', '铁矿石/I', '铝合金/AD', '锰硅/SM',
        '鸡蛋/JD',
    ]
    return sorted(list(set(varieties_list)))


def get_default_listing_dates():
    """预设晚于 2024-01-01 上市品种的上市日期（YYYY-MM-DD）"""
    return {
        '丙烯/PL': '2025-07-22',
        '双胶纸/OP': '2025-07-10',
        '多晶硅/PS': '2024-12-26',
        '瓶片/PR': '2024-07-12',
        '铝合金/AD': '2025-06-10',
        '纯苯/BZ': '2025-09-26',
    }


def load_variety_listing_dates():
    listing_dates = get_default_listing_dates()
    if os.path.exists(LISTING_DATES_FILE):
        try:
            with open(LISTING_DATES_FILE, 'r', encoding='utf-8') as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                for k, v in saved.items():
                    if v:
                        if k not in listing_dates or str(v) < str(listing_dates[k]):
                            listing_dates[k] = str(v)
        except Exception as e:
            print(f'[{get_current_time_str()}] ⚠️ 读取上市日期缓存异常: {e}')
    return listing_dates


def save_variety_listing_dates(listing_dates):
    atomic_write_json(LISTING_DATES_FILE, listing_dates)


def is_variety_listed_on_date(variety_name, date_str, listing_dates):
    listing_date = listing_dates.get(variety_name)
    if not listing_date:
        return True
    return date_str >= listing_date


def sync_checkpoint_with_listing_dates(checkpoint, listing_dates):
    """若某品种已确认上市日期 L，则将早于 L 的历史记录统一归类为 unlisted，避免重复请求"""
    changed = False
    for date_str, day_map in checkpoint.items():
        if not isinstance(day_map, dict):
            continue
        for variety_name, status in list(day_map.items()):
            listing_date = listing_dates.get(variety_name)
            if listing_date and date_str < listing_date and status != 'unlisted':
                day_map[variety_name] = 'unlisted'
                changed = True
    return changed


def load_existing_data_for_date(output_folder, date_str, raw_varieties, day_checkpoint=None):
    """
    读取本地已生成的当日 Excel 文件，支持断点续传。
    同时结合 day_checkpoint 恢复“确认无数据 / 未上市”的品种，避免下次重跑重复抓取。
    """
    excel_path = os.path.join(
        output_folder, f'全品种期货持仓龙虎榜汇总_{date_str}.xlsx'
    )
    parsed_variety_data = {}
    sheet_to_variety = {
        re.sub(r'[\\/*?:\[\]]', '_', v)[:31]: v for v in raw_varieties
    }

    if os.path.exists(excel_path):
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            for s_name in wb.sheetnames:
                if s_name == '统计汇总':
                    continue

                original_variety_name = sheet_to_variety.get(s_name, s_name)
                if original_variety_name not in raw_varieties:
                    continue

                ws = wb[s_name]
                main_contract = '全合约'
                title_cell = ws.cell(row=1, column=1).value
                if title_cell and '合约:' in str(title_cell):
                    main_contract = str(title_cell).split('合约:')[1].strip()

                if main_contract not in ('全合约', '未上市'):
                    print(
                        f'[{get_current_time_str()}] 🔄 检测到历史缓存 {date_str} [{original_variety_name}] 为非全合约 ({main_contract})，将重新抓取全合约数据！'
                    )
                    continue

                df_full = pd.read_excel(excel_path, sheet_name=s_name, header=1)
                cols = df_full.columns.tolist()

                if len(cols) >= 4:
                    df_long = df_full.iloc[:, :4].copy()
                    df_long.columns = ['席位/期货公司', '持仓量', '增减量', '净持仓']
                    df_long = df_long.dropna(subset=['席位/期货公司'])
                    df_long['num_val'] = df_long['净持仓'].apply(
                        lambda x: parse_net_position(str(x))
                    )
                else:
                    df_long = pd.DataFrame()

                if len(cols) >= 9:
                    df_short = df_full.iloc[:, 5:9].copy()
                    df_short.columns = ['席位/期货公司', '持仓量', '增减量', '净持仓']
                    df_short = df_short.dropna(subset=['席位/期货公司'])
                    df_short['num_val'] = df_short['净持仓'].apply(
                        lambda x: parse_net_position(str(x))
                    )
                else:
                    df_short = pd.DataFrame()

                parsed_variety_data[original_variety_name] = {
                    'long': df_long,
                    'short': df_short,
                    'main_contract': main_contract,
                }
            wb.close()
        except Exception as e:
            print(f'[{get_current_time_str()}] ⚠️ 恢复历史缓存数据异常 ({date_str}): {e}')

    if isinstance(day_checkpoint, dict):
        for v_name, status in day_checkpoint.items():
            if v_name in raw_varieties and v_name not in parsed_variety_data:
                if status in ('no_data', 'unlisted'):
                    parsed_variety_data[v_name] = {
                        'long': pd.DataFrame(),
                        'short': pd.DataFrame(),
                        'main_contract': '未上市' if status == 'unlisted' else '全合约',
                    }

    return parsed_variety_data


def export_excel_for_date(parsed_variety_data, date_str, output_folder, quiet=False):
    """将单日数据原子化导出为独立的本地 Excel 文件（先写临时文件再替换，防中断损坏）"""
    if not os.path.exists(output_folder):
        os.makedirs(output_folder, exist_ok=True)

    output_file = os.path.join(
        output_folder, f'全品种期货持仓龙虎榜汇总_{date_str}.xlsx'
    )
    temp_file = os.path.join(
        output_folder, f'.tmp_全品种期货持仓龙虎榜汇总_{date_str}_{os.getpid()}.xlsx'
    )

    group1_targets = ['永安期货', '国泰君安', '东证期货', '高盛期货']
    group2_targets = ['方正中期', '东方财富', '平安期货', '徽商期货']

    summary_records = []

    for variety_name, v_data in parsed_variety_data.items():
        df_l = v_data['long']
        df_s = v_data['short']
        main_contract = v_data['main_contract']

        if (df_l.empty and df_s.empty) or main_contract != '全合约':
            continue

        df_l_top10 = df_l.head(10) if not df_l.empty else pd.DataFrame()
        df_s_top10 = df_s.head(10) if not df_s.empty else pd.DataFrame()

        g1_l_count = sum(
            1
            for _, r in df_l_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group1_targets)
        )
        g1_l_inc = sum(
            1
            for _, r in df_l_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group1_targets)
            and parse_change_val(str(r.get('增减量', ''))) > 0
        )

        g1_s_count = sum(
            1
            for _, r in df_s_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group1_targets)
        )
        g1_s_inc = sum(
            1
            for _, r in df_s_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group1_targets)
            and parse_change_val(str(r.get('增减量', ''))) > 0
        )

        g2_l_count = sum(
            1
            for _, r in df_l_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group2_targets)
        )
        g2_l_inc = sum(
            1
            for _, r in df_l_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group2_targets)
            and parse_change_val(str(r.get('增减量', ''))) > 0
        )

        g2_s_count = sum(
            1
            for _, r in df_s_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group2_targets)
        )
        g2_s_inc = sum(
            1
            for _, r in df_s_top10.iterrows()
            if check_company_match(str(r['席位/期货公司']), group2_targets)
            and parse_change_val(str(r.get('增减量', ''))) > 0
        )

        summary_records.append({
            '日期': date_str,
            '品种': variety_name,
            '主力合约': main_contract,
            '组1(永安/国泰/东证/高盛) 多头 Top10 出现数': g1_l_count,
            '组1多头增仓': g1_l_inc,
            '组1(永安/国泰/东证/高盛) 空头 Top10 出现数': g1_s_count,
            '组1空头增仓': g1_s_inc,
            '组2(方正中期/东财/平安/徽商) 多头 Top10 出现数': g2_l_count,
            '组2多头增仓': g2_l_inc,
            '组2(方正中期/东财/平安/徽商) 空头 Top10 出现数': g2_s_count,
            '组2空头增仓': g2_s_inc,
        })

    try:
        with pd.ExcelWriter(temp_file, engine='openpyxl') as writer:
            if summary_records:
                df_summary = pd.DataFrame(summary_records)
                df_summary['__sort_key1'] = (
                    df_summary['组1(永安/国泰/东证/高盛) 多头 Top10 出现数']
                    + df_summary['组1(永安/国泰/东证/高盛) 空头 Top10 出现数']
                )
                df_summary = df_summary.sort_values(
                    by=[
                        '__sort_key1',
                        '组1(永安/国泰/东证/高盛) 多头 Top10 出现数',
                    ],
                    ascending=False,
                ).reset_index(drop=True)
                df_summary = df_summary.drop(columns=['__sort_key1'])
                df_summary.to_excel(writer, sheet_name='统计汇总', index=False)
            else:
                pd.DataFrame([{'提示': '该日期无可用全合约持仓数据'}]).to_excel(
                    writer, sheet_name='统计汇总', index=False
                )

            for variety_name, v_data in parsed_variety_data.items():
                df_l = v_data['long']
                df_s = v_data['short']
                main_contract = v_data['main_contract']

                if (df_l.empty and df_s.empty) or main_contract != '全合约':
                    continue

                clean_l = (
                    df_l.drop(columns=['num_val']) if 'num_val' in df_l.columns else df_l
                )
                clean_s = (
                    df_s.drop(columns=['num_val']) if 'num_val' in df_s.columns else df_s
                )

                safe_sheet_name = re.sub(r'[\\/*?:\[\]]', '_', variety_name)[:31]

                if not clean_l.empty:
                    clean_l.to_excel(
                        writer,
                        sheet_name=safe_sheet_name,
                        startcol=0,
                        startrow=1,
                        index=False,
                    )
                if not clean_s.empty:
                    clean_s.to_excel(
                        writer,
                        sheet_name=safe_sheet_name,
                        startcol=5,
                        startrow=1,
                        index=False,
                    )

                ws = writer.sheets[safe_sheet_name]
                ws.cell(
                    row=1,
                    column=1,
                    value=f'【多头龙虎榜 (按净持仓从多到少)】 日期: {date_str} 合约: {main_contract}',
                )
                ws.cell(
                    row=1,
                    column=6,
                    value=f'【空头龙虎榜 (按净持仓从少到多)】 日期: {date_str} 合约: {main_contract}',
                )

        wb = openpyxl.load_workbook(temp_file)
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
            for col in ws.columns:
                max_len = 0
                col_letter = col[0].column_letter
                for cell in col:
                    if cell.value is not None:
                        length = sum(
                            2 if ord(char) > 127 else 1 for char in str(cell.value)
                        )
                        if length > max_len:
                            max_len = length
                ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

        wb.save(temp_file)
        wb.close()
        os.replace(temp_file, output_file)

        if not quiet:
            print(
                f'[{get_current_time_str()}] ✅ 交易日【{date_str}】本地 Excel 已保存: {output_file}'
            )
    except Exception as e:
        print(f'[{get_current_time_str()}] ⚠️ 保存 Excel 异常 ({date_str}): {e}')
        if os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except Exception:
                pass


def persist_state(
    parsed_variety_data,
    raw_varieties,
    date_str,
    output_folder,
    listing_dates,
    listing_dirty,
    checkpoint,
    checkpoint_dirty,
    write_excel=True,
    quiet=True,
):
    """统一持久化账本、上市日期与当日 Excel，返回 (listing_dirty, checkpoint_dirty)"""
    if listing_dirty:
        save_variety_listing_dates(listing_dates)
        listing_dirty = False

    if checkpoint is not None and checkpoint_dirty:
        save_checkpoint(checkpoint)
        checkpoint_dirty = False

    if write_excel and parsed_variety_data is not None:
        ordered_data = {
            k: parsed_variety_data[k]
            for k in raw_varieties
            if k in parsed_variety_data
        }
        export_excel_for_date(ordered_data, date_str, output_folder, quiet=quiet)

    return listing_dirty, checkpoint_dirty


def parse_cli_args():
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument('--range', dest='date_range', default=None)
    parser.add_argument('--to-today', action='store_true', default=False)
    parser.add_argument('--max-hours', type=float, default=None)
    args, _ = parser.parse_known_args()
    return args


def resolve_date_range(user_input_raw, to_today=False):
    today_str = get_beijing_today_yyyymmdd()
    default_start = '20240101'

    if not user_input_raw:
        return default_start, today_str if (to_today or is_ci_env()) else '20261031'

    raw = user_input_raw.strip().lower()
    if raw in ('today', 'latest'):
        return default_start, today_str

    if '-' not in raw:
        return default_start, today_str if to_today else raw

    parts = raw.split('-', 1)
    start_str = parts[0].strip() or default_start
    end_part = parts[1].strip()
    if end_part in ('today', 'latest', ''):
        end_str = today_str
    else:
        end_str = end_part
    return start_str, end_str


def main():
    args = parse_cli_args()
    os.makedirs(OUTPUT_ROOT, exist_ok=True)
    restore_cookies_from_env()

    if args.max_hours is not None:
        max_run_seconds = max(60, int(args.max_hours * 3600) - 600)
    else:
        env_max = os.environ.get('QHKCH_MAX_SECONDS', '').strip()
        if env_max.isdigit():
            max_run_seconds = max(60, int(env_max))
        else:
            max_run_seconds = DEFAULT_MAX_RUN_SECONDS

    listing_dates = load_variety_listing_dates()
    save_variety_listing_dates(listing_dates)

    checkpoint = load_checkpoint()
    if sync_checkpoint_with_listing_dates(checkpoint, listing_dates):
        save_checkpoint(checkpoint)

    raw_varieties = get_configured_varieties()
    total_varieties = len(raw_varieties)

    print('=' * 65)
    print(f'[{get_current_time_str()}] 📂 本地数据保存目录: {OUTPUT_ROOT}')
    print(f'[{get_current_time_str()}] 📌 断点续传账本: {CHECKPOINT_FILE}')
    print(
        f'[{get_current_time_str()}] 📅 丙烯/PL 上市日期已配置为: {listing_dates.get("丙烯/PL")}'
    )

    if args.date_range:
        user_input_raw = args.date_range
    elif is_ci_env():
        user_input_raw = f'20240101-{get_beijing_today_yyyymmdd()}'
    else:
        user_input_raw = input_with_timeout(
            '请输入想要抓取的时间范围 (默认回车使用 20240101-最新，支持 20240101-today): ',
            timeout=10,
        )
    print('=' * 65)

    start_str, end_str = resolve_date_range(user_input_raw, to_today=args.to_today)
    target_dates = get_trade_days_in_range(start_str, end_str)

    completed_days_count = 0
    remaining_variety_tasks = 0
    for d_str in target_dates:
        day_cp = checkpoint.get(d_str, {})
        done_today = sum(1 for v in raw_varieties if v in day_cp)
        if done_today >= total_varieties:
            completed_days_count += 1
        else:
            remaining_variety_tasks += sum(
                1
                for v in raw_varieties
                if v not in day_cp and is_variety_listed_on_date(v, d_str, listing_dates)
            )

    print(
        f'[{get_current_time_str()}] 📌 目标时间段 ({start_str} 至 {end_str}) 共有交易日 {len(target_dates)} 天'
        f' | 已完整完成 {completed_days_count} 天 | 待抓取品种任务约 {remaining_variety_tasks} 项'
    )

    if remaining_variety_tasks == 0 and completed_days_count == len(target_dates):
        print(
            f'[{get_current_time_str()}] ✅ 目标时间范围内所有品种均已在断点账本中完成，无需重新获取！'
        )
        return

    username = os.environ.get('QHKCH_USER', '')
    password = os.environ.get('QHKCH_PWD', '')
    headless_mode = os.environ.get('QHKCH_HEADLESS', 'false').lower() == 'true'

    script_start_time = time.time()
    print(
        f'[{get_current_time_str()}] ⏱️ 启动定时守护：单次运行上限 {max_run_seconds / 60:.0f} 分钟（约 3 小时预算），超时自动保存并安全退出。'
    )

    current_date_str = None
    current_parsed_data = None
    checkpoint_dirty = False
    listing_dirty = False

    with sync_playwright() as p:
        launch_args = [
            '--ignore-certificate-errors',
            '--ignore-ssl-errors',
            '--allow-insecure-localhost',
            '--disable-blink-features=AutomationControlled',
            '--start-maximized',
        ]

        browser = None
        if not is_ci_env():
            try:
                browser = p.chromium.launch(
                    channel='chrome',
                    headless=headless_mode,
                    slow_mo=random.randint(80, 150),
                    args=launch_args,
                )
                print(f'[{get_current_time_str()}] 🌐 已启动本机真实 Chrome 浏览器（防检测模式）')
            except Exception:
                browser = None

        if browser is None:
            browser = p.chromium.launch(
                headless=headless_mode,
                slow_mo=random.randint(80, 150),
                args=launch_args,
            )
            print(
                f'[{get_current_time_str()}] 🌐 已启动 Chromium 浏览器 (headless={headless_mode})'
            )

        context = browser.new_context(
            ignore_https_errors=True,
            no_viewport=True,
            locale='zh-CN',
            timezone_id='Asia/Shanghai',
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
        )
        apply_stealth_scripts(context)
        page = context.new_page()

        page.set_default_timeout(60000)
        page.set_default_navigation_timeout(60000)

        page = auto_login_and_close_ad(page, context, username, password)
        if not page:
            print(f'[{get_current_time_str()}] ❌ 登录状态获取失败，退出程序！')
            try:
                page.screenshot(path=os.path.join(BASE_DIR, 'login_fail.png'))
            except Exception:
                pass
            browser.close()
            return

        time_out_triggered = False
        session_fetched_count = 0

        try:
            for d_idx, date_str in enumerate(target_dates, 1):
                current_date_str = date_str
                unflushed_day_fetched = 0

                if time.time() - script_start_time > max_run_seconds:
                    print(
                        f'\n[{get_current_time_str()}] ⏰ 【定时上限触发】运行时间已达上限，准备安全退出...'
                    )
                    time_out_triggered = True
                    break

                day_cp = checkpoint.setdefault(date_str, {})
                parsed_variety_data = load_existing_data_for_date(
                    OUTPUT_ROOT, date_str, raw_varieties, day_checkpoint=day_cp
                )
                current_parsed_data = parsed_variety_data

                for v_name, v_info in parsed_variety_data.items():
                    if v_name not in day_cp:
                        if v_info['main_contract'] == '未上市':
                            day_cp[v_name] = 'unlisted'
                        elif not v_info['long'].empty or not v_info['short'].empty:
                            day_cp[v_name] = 'has_data'
                        else:
                            day_cp[v_name] = 'no_data'
                        checkpoint_dirty = True

                listed_today_varieties = [
                    v
                    for v in raw_varieties
                    if is_variety_listed_on_date(v, date_str, listing_dates)
                ]
                unlisted_today_count = len(raw_varieties) - len(listed_today_varieties)

                unlisted_added = False
                for v in raw_varieties:
                    if v not in day_cp and not is_variety_listed_on_date(
                        v, date_str, listing_dates
                    ):
                        day_cp[v] = 'unlisted'
                        checkpoint_dirty = True
                        unlisted_added = True
                    if day_cp.get(v) == 'unlisted' and v not in parsed_variety_data:
                        parsed_variety_data[v] = {
                            'long': pd.DataFrame(),
                            'short': pd.DataFrame(),
                            'main_contract': '未上市',
                        }

                if unlisted_added or checkpoint_dirty or listing_dirty:
                    listing_dirty, checkpoint_dirty = persist_state(
                        parsed_variety_data,
                        raw_varieties,
                        date_str,
                        OUTPUT_ROOT,
                        listing_dates,
                        listing_dirty,
                        checkpoint,
                        checkpoint_dirty,
                        write_excel=unlisted_added,
                        quiet=True,
                    )

                done_count_today = sum(1 for v in raw_varieties if v in day_cp)
                if done_count_today >= total_varieties:
                    print(
                        f'[{get_current_time_str()}] ⏩ [进度 {d_idx}/{len(target_dates)}] {date_str} 已完整记录 ({done_count_today}/{total_varieties}品种)，跳过！'
                    )
                    continue

                print(
                    f"\n{'=' * 20} [{get_current_time_str()}] [进度 {d_idx}/{len(target_dates)}] 处理日期: {date_str} (已完成 {done_count_today}/{total_varieties} 品种，当日未上市 {unlisted_today_count} 个) {'=' * 20}"
                )

                pending_varieties = [
                    v for v in listed_today_varieties if v not in day_cp
                ]
                random.shuffle(pending_varieties)

                for raw_variety in pending_varieties:
                    if time.time() - script_start_time > max_run_seconds:
                        print(
                            f'[{get_current_time_str()}] ⏰ 【定时上限触发】正在保存当前已抓取的断点数据...'
                        )
                        time_out_triggered = True
                        break

                    variety_search_kw = (
                        raw_variety.split('/')[0] if '/' in raw_variety else raw_variety
                    )
                    variety_code = (
                        raw_variety.split('/')[1] if '/' in raw_variety else ''
                    )
                    display_variety_name = raw_variety

                    long_rows = []
                    short_rows = []
                    is_strict_all_contract = False
                    detected_contract = '未知'
                    start_t = time.time()

                    for fetch_attempt in range(1, 4):
                        try:
                            encoded_variety = urllib.parse.quote(variety_search_kw)
                            target_url = f'https://x.qhkch.com/variety/position?variety={encoded_variety}&code=all&date={date_str}'
                            safe_goto(page, target_url)

                            simulate_human_behavior(page)

                            start_time = time.time()
                            has_data = False
                            no_data_flag = False
                            while time.time() - start_time < 10:
                                page.wait_for_timeout(random.randint(450, 750))
                                page_status = page.evaluate("""
                                    () => {
                                        const bodyText = document.body.innerText || '';
                                        const tables = document.querySelectorAll('table');
                                        let hasTableWithData = false;
                                        for (let t of tables) {
                                            if (t && t.querySelectorAll && t.querySelectorAll('tr').length > 1) {
                                                hasTableWithData = true;
                                                break;
                                            }
                                        }
                                        const noData = bodyText.includes('暂无数据') || bodyText.includes('没有数据');
                                        const isLogin = bodyText.includes('登录') && bodyText.includes('密码');
                                        return { hasData: hasTableWithData, noData: noData, isLogin: isLogin };
                                    }
                                """)
                                if page_status['isLogin']:
                                    print(
                                        f'[{get_current_time_str()}] ⚠️ 警告：检测到页面跳转回登录页，尝试重新登录恢复...'
                                    )
                                    page = auto_login_and_close_ad(
                                        page, context, username, password
                                    )
                                    if page:
                                        safe_goto(page, target_url)
                                        continue
                                    else:
                                        time_out_triggered = True
                                        break
                                if page_status['noData']:
                                    no_data_flag = True
                                    break
                                if page_status['hasData']:
                                    has_data = True
                                    break

                            if time_out_triggered:
                                break

                            is_ok, detected_contract = inspect_and_enforce_all_contract(
                                page, variety_search_kw, variety_code
                            )
                            if not is_ok:
                                print(
                                    f'[{get_current_time_str()}] ⚠️ [{display_variety_name}] 第 {fetch_attempt}/3 次检测为非全合约 ({detected_contract})，正在重新加载全合约页面...'
                                )
                                page.wait_for_timeout(random.randint(1000, 1800))
                                continue

                            is_strict_all_contract = True

                            if has_data and not no_data_flag:
                                table_data = page.evaluate("""
                                    () => {
                                        let longData = [];
                                        let shortData = [];
                                        const tables = document.querySelectorAll('table');
                                        if (!tables || tables.length === 0) return { long_table: [], short_table: [] };

                                        tables.forEach((table) => {
                                            if (!table || !table.parentElement) return;
                                            let parent = table.parentElement;
                                            let cardText = "";
                                            for (let i = 0; i < 3; i++) {
                                                if (parent && typeof parent.innerText === 'string') {
                                                    cardText += " " + parent.innerText;
                                                    parent = parent.parentElement;
                                                } else {
                                                    break;
                                                }
                                            }

                                            const rows = Array.from(table.querySelectorAll('tr')).map(tr => {
                                                return Array.from(tr.querySelectorAll('th, td')).map(td => td ? td.innerText.trim() : "");
                                            }).filter(cells => cells.length > 0);

                                            if ((cardText.includes('多头') || cardText.includes('多头持仓')) && longData.length === 0 && rows.length > 1) {
                                                longData = rows;
                                            } 
                                            else if ((cardText.includes('空头') || cardText.includes('空头持仓')) && shortData.length === 0 && rows.length > 1) {
                                                shortData = rows;
                                            }
                                        });

                                        if (longData.length === 0 && tables.length > 0 && tables[0]) {
                                            longData = Array.from(tables[0].querySelectorAll('tr')).map(tr => 
                                                Array.from(tr.querySelectorAll('th, td')).map(td => td ? td.innerText.trim() : "")
                                            ).filter(cells => cells.length > 0);
                                        }
                                        if (shortData.length === 0 && tables.length > 1 && tables[1]) {
                                            shortData = Array.from(tables[1].querySelectorAll('tr')).map(tr => 
                                                Array.from(tr.querySelectorAll('th, td')).map(td => td ? td.innerText.trim() : "")
                                            ).filter(cells => cells.length > 0);
                                        }

                                        return { long_table: longData, short_table: shortData };
                                    }
                                """)

                                long_rows = table_data.get('long_table', [])
                                short_rows = table_data.get('short_table', [])

                            break

                        except Exception as e:
                            print(
                                f'[{get_current_time_str()}] ⚠️ 品种 {display_variety_name} 第 {fetch_attempt} 次抓取异常: {e}'
                            )

                    if time_out_triggered:
                        break

                    if not is_strict_all_contract:
                        print(
                            f'[{get_current_time_str()}] ❌ 跳过写入: 日期 {date_str} | 品种 {display_variety_name} 未能确认处于【全合约】(当前: {detected_contract})，未计入完成账本，下次将自动续抓！'
                        )
                        continue

                    long_list = []
                    for row in long_rows:
                        if len(row) >= 2 and row[0] not in ['席位', '持仓', '合计', '']:
                            net_val = row[3] if len(row) > 3 else ''
                            long_list.append({
                                '席位/期货公司': row[0],
                                '持仓量': row[1] if len(row) > 1 else '',
                                '增减量': row[2] if len(row) > 2 else '',
                                '净持仓': net_val,
                                'num_val': parse_net_position(net_val),
                            })

                    short_list = []
                    for row in short_rows:
                        if len(row) >= 2 and row[0] not in ['席位', '持仓', '合计', '']:
                            net_val = row[3] if len(row) > 3 else ''
                            short_list.append({
                                '席位/期货公司': row[0],
                                '持仓量': row[1] if len(row) > 1 else '',
                                '增减量': row[2] if len(row) > 2 else '',
                                '净持仓': net_val,
                                'num_val': parse_net_position(net_val),
                            })

                    df_long = pd.DataFrame(long_list)
                    if not df_long.empty:
                        df_long = df_long.sort_values(
                            by='num_val', ascending=False
                        ).reset_index(drop=True)

                    df_short = pd.DataFrame(short_list)
                    if not df_short.empty:
                        df_short = df_short.sort_values(
                            by='num_val', ascending=True
                        ).reset_index(drop=True)

                    has_any_rows = (not df_long.empty) or (not df_short.empty)
                    if has_any_rows:
                        prev_listing = listing_dates.get(display_variety_name)
                        if not prev_listing or date_str < prev_listing:
                            listing_dates[display_variety_name] = date_str
                            listing_dirty = True
                            if sync_checkpoint_with_listing_dates(checkpoint, listing_dates):
                                checkpoint_dirty = True
                        day_cp[display_variety_name] = 'has_data'
                    else:
                        day_cp[display_variety_name] = 'no_data'
                    checkpoint_dirty = True

                    parsed_variety_data[display_variety_name] = {
                        'long': df_long,
                        'short': df_short,
                        'main_contract': '全合约',
                    }
                    session_fetched_count += 1
                    unflushed_day_fetched += 1

                    should_flush_excel = (
                        unflushed_day_fetched >= EXCEL_FLUSH_INTERVAL
                        or time_out_triggered
                    )
                    listing_dirty, checkpoint_dirty = persist_state(
                        parsed_variety_data,
                        raw_varieties,
                        date_str,
                        OUTPUT_ROOT,
                        listing_dates,
                        listing_dirty,
                        checkpoint,
                        checkpoint_dirty,
                        write_excel=should_flush_excel,
                        quiet=True,
                    )
                    if should_flush_excel:
                        unflushed_day_fetched = 0

                    done_now = sum(1 for v in raw_varieties if v in day_cp)
                    elapsed = time.time() - start_t
                    print(
                        f'[{get_current_time_str()}] [{done_now}/{total_varieties}] 日期: {date_str} | 品种: {display_variety_name:<10} | 合约: 全合约      | 多头: {len(df_long):2d}条 | 空头: {len(df_short):2d}条 | 耗时: {elapsed:.1f}s'
                    )

                    sleep_sec = random.uniform(2.5, 6.0)
                    time.sleep(sleep_sec)

                    if session_fetched_count % 15 == 0:
                        rest_sec = random.uniform(10.0, 20.0)
                        print(
                            f'[{get_current_time_str()}] ☕ 模拟人工阅览间歇，休息 {rest_sec:.1f} 秒...'
                        )
                        time.sleep(rest_sec)

                listing_dirty, checkpoint_dirty = persist_state(
                    parsed_variety_data,
                    raw_varieties,
                    date_str,
                    OUTPUT_ROOT,
                    listing_dates,
                    listing_dirty,
                    checkpoint,
                    checkpoint_dirty,
                    write_excel=True,
                    quiet=False,
                )

                if time_out_triggered:
                    break

        except KeyboardInterrupt:
            print(
                f'\n[{get_current_time_str()}] 🛑 检测到手动中断 (Ctrl+C)，正在紧急保存当前进度...'
            )
            if current_date_str and current_parsed_data:
                persist_state(
                    current_parsed_data,
                    raw_varieties,
                    current_date_str,
                    OUTPUT_ROOT,
                    listing_dates,
                    listing_dirty,
                    checkpoint,
                    checkpoint_dirty,
                    write_excel=True,
                    quiet=False,
                )
        except Exception as e:
            print(
                f'\n[{get_current_time_str()}] ❌ 运行发生未捕获异常 ({e})，正在尝试保存当前进度...'
            )
            if current_date_str and current_parsed_data:
                persist_state(
                    current_parsed_data,
                    raw_varieties,
                    current_date_str,
                    OUTPUT_ROOT,
                    listing_dates,
                    listing_dirty,
                    checkpoint,
                    checkpoint_dirty,
                    write_excel=True,
                    quiet=False,
                )
        finally:
            try:
                browser.close()
            except Exception:
                pass

    if time_out_triggered:
        print(
            f"\n{'=' * 20} [{get_current_time_str()}] ⏳ 已达到单次运行上限并安全退出。当前进度已全部保存，下次运行将自动接续！ {'=' * 20}"
        )
    else:
        print(
            f"\n{'=' * 20} [{get_current_time_str()}] 🎉 抓取流程已结束！ {'=' * 20}"
        )
    print(
        f'[{get_current_time_str()}] 📁 所有每日 Excel 表单均保存在: {OUTPUT_ROOT}'
    )


if __name__ == '__main__':
    main()
