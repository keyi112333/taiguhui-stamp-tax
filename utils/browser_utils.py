import subprocess
import time
import os
from log.loggingConfig import  logger
from typing import Optional, Dict
from enum import Enum
from playwright.sync_api import sync_playwright, BrowserType, Browser, Page, Playwright
# from playwright.async_api import async_playwright
# from playwright_stealth import stealth_sync
from dataclasses import dataclass


@dataclass
class PlaywrightBrowser:
    """封装 Playwright 浏览器相关对象的类"""
    playwright: Playwright
    browser: Browser
    page: Page
    bank_code: Optional[str] = None  # 添加银行代码属性
    
    def get_user_data_dir(self) -> Optional[str]:
        """获取当前浏览器使用的用户数据目录"""
        try:
            # 从browser对象中获取用户数据目录
            if hasattr(self.browser, "_impl_obj") and hasattr(self.browser._impl_obj, "_options"):
                return self.browser._impl_obj._options.get("userDataDir")
            return None
        except Exception:
            return None

    def close(self):
        """关闭浏览器和清理资源的方法"""
        try:
            # 采用分步式关闭，避免异常
            try:
                if self.page:
                    self.page.close()
            except Exception as e:
                logger.warning(f"关闭页面时出现警告: {str(e)}")
                
            try:
                if self.browser:
                    self.browser.close()
            except Exception as e:
                logger.warning(f"关闭浏览器时出现警告: {str(e)}")
                
            try:
                if self.playwright:
                    self.playwright.stop()
            except Exception as e:
                logger.warning(f"停止playwright时出现警告: {str(e)}")
                
        except Exception as e:
            logger.error(f"关闭浏览器时发生错误: {str(e)}")

class BrowserType(Enum):
    EDGE = "msedge"
    CHROME = "chrome"
    CHROMIUM = "chromium"


# 默认浏览器配置
DEFAULT_BROWSER_CONFIGS = {
    BrowserType.EDGE: {
        "process_name": "msedge.exe",
        "default_path": r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        "extensions_dir": r"C:\playwright\edge_user_data\Default\Extensions"
    },
    BrowserType.CHROME: {
        "process_name": "chrome.exe",
        "default_path": r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        "extensions_dir": r"C:\playwright\chrome_user_data\Default\Extensions"
    },
    BrowserType.CHROMIUM: {
        "process_name": "chrome.exe",
        "default_path": None,
        "extensions_dir": r"C:\playwright\chromium_user_data\Default\Extensions"
    }
}


# 主要使用的启动方式
def start_browser_with_playwright(
    browser_type: BrowserType = BrowserType.EDGE,
    user_data_dir: Optional[str] = None,
    bank_code: Optional[str] = None  # 新增银行代码参数
) -> PlaywrightBrowser:
    # """
    # 同步版本的浏览器启动函数
    
    # Args:
    #     browser_type: 浏览器类型
    #     user_data_dir: 用户数据目录
    #     bank_code: 银行代码，用于区分不同银行的配置
    
    # Returns:
    #     PlaywrightBrowser: 包含 playwright, browser 和 page 的对象
    # """
    
    try:
        # 确保清理已存在的进程
        try:
            os.system(f"taskkill /f /im {browser_type.value}.exe 2>nul")
            os.system("taskkill /f /im playwright.exe 2>nul")
            time.sleep(2)
        except Exception as e:
            logger.warning(f"清理浏览器进程时出现警告（可忽略）: {str(e)}")


        # 如果没有指定用户数据目录，则根据银行代码创建目录
        if user_data_dir is None or user_data_dir == "":
            current_dir = os.getcwd()
            current_dir = os.path.join(current_dir, "browser")
            
            # 根据银行代码设置不同的用户数据目录
            if bank_code:
                profile_dir = os.path.join(current_dir, bank_code)
            else:
                profile_dir = os.path.join(current_dir, "default")
                
            if browser_type == BrowserType.EDGE:
                user_data_dir = os.path.join(profile_dir, "msedge")
            elif browser_type == BrowserType.CHROME:
                user_data_dir = os.path.join(profile_dir, "chrome")
            else:
                user_data_dir = os.path.join(profile_dir, "chromium")

        # 检查用户数据目录是否存在
        is_new_profile = not os.path.exists(user_data_dir)
        if is_new_profile:
            logger.info(f"创建新的用户数据目录: {user_data_dir}")
        else:
            logger.info(f"使用现有的用户数据目录: {user_data_dir}")

        p = sync_playwright().start()
        
        # 修改浏览器启动选项
        browser_options = {
            'user_data_dir': user_data_dir,
            'headless': False,
            'viewport': None,
            'no_viewport': True,
            'args': [
                '--start-maximized',
                '--allow-running-insecure-content',
                '--enable-features=NetworkService,NetworkServiceInProcess',
                '--force-device-scale-factor=1',
            ],
            'ignore_default_args': [
                '--disable-extensions',
                '--enable-automation',
                '--no-sandbox',
            ],
        }
        
        # 根据银行代码添加特定配置
        if bank_code:
            # 这里可以根据不同银行添加特定的启动参数
            if bank_code == "ICBC":
                # 工商银行特定配置
                # browser_options['args'].append('--disable-web-security')
                pass

                # extension_path = os.path.join(os.path.dirname(__file__), "extensions-gitignore", "ICBC")
                #
                # browser_options['args'].append(f"--disable-extensions-except={extension_path}")
                # browser_options['args'].append(f"--load-extension={extension_path}")

            elif bank_code == "CIB":
                # 兴业银行特定配置
                browser_options['args'].extend([
                    '--allow-file-access-from-files',
                    '--disable-web-security',
                    '--disable-features=IsolateOrigins,site-per-process',
                    '--disable-site-isolation-trials',
                    '--enable-features=NetworkServiceInProcess'
                ])
                # 为兴业银行专门设置Cookie处理选项
                browser_options['ignore_https_errors'] = True
                # 清理可能有问题的兴业银行Cookie
                cookies_path = os.path.join(user_data_dir, 'Default', 'Network', 'Cookies')
                if os.path.exists(cookies_path):
                    try:
                        backup_path = cookies_path + '.bak'
                        if os.path.exists(backup_path):
                            os.remove(backup_path)
                        os.rename(cookies_path, backup_path)
                        logger.info(f"已备份兴业银行Cookie文件: {cookies_path}")
                    except Exception as e:
                        logger.warning(f"备份Cookie文件失败: {str(e)}")
        
        # 根据浏览器类型添加特定配置
        if browser_type == BrowserType.EDGE:
            browser_options['channel'] = 'msedge'
            clear_only_download_records(user_dir=user_data_dir)
        elif browser_type == BrowserType.CHROME:
            browser_options['channel'] = 'chrome'


        # 启动浏览器
        browser = p.chromium.launch_persistent_context(**browser_options)

        browser.clear_cookies()
        
        # 如果是新配置，给予额外的加载时间
        if is_new_profile:
            logger.info("等待浏览器加载...")
            time.sleep(5)
        else:
            time.sleep(2)
        
        # 获取或创建页面后立即设置最大化
        page = browser.pages[0] if browser.pages else browser.new_page()
        
        # 添加最大化确认
        page.evaluate("""() => {
            window.moveTo(0, 0);
            window.resizeTo(
                window.screen.availWidth,
                window.screen.availHeight
            );
        }""")
        
        logger.info(f"浏览器已启动，使用配置: {bank_code if bank_code else '默认'}")
        return PlaywrightBrowser(
            playwright=p,
            browser=browser,
            page=page,
            bank_code=bank_code  # 设置银行代码
        )
        
    except Exception as e:
        logger.error(f"使用 Playwright 启动浏览器失败: {str(e)}")
        # 确保资源被正确清理
        try:
            if 'p' in locals():
                p.stop()
        except:
            pass
        raise

def restart_browser(
    playwright_browser, 
    browser_type: BrowserType,
    user_data_dir: Optional[str] = None,
    bank_code: Optional[str] = None
) -> PlaywrightBrowser:
    """
    安全关闭并重启浏览器
    
    Args:
        playwright_browser: 当前的浏览器对象
        browser_type: 浏览器类型
        user_data_dir: 用户数据目录
        bank_code: 银行代码
        
    Returns:
        PlaywrightBrowser: 新的浏览器对象
    """
    # 安全关闭浏览器
    try:
        if playwright_browser:
            try:
                if playwright_browser.page:
                    playwright_browser.page.close()
            except Exception as e:
                logger.warning(f"关闭页面时出现警告（可忽略）: {str(e)}")
            try:
                if playwright_browser.browser:
                    playwright_browser.browser.close()
            except Exception as e:
                logger.warning(f"关闭浏览器上下文时出现警告（可忽略）: {str(e)}")
            try:
                if playwright_browser.playwright:
                    playwright_browser.playwright.stop()
            except Exception as e:
                logger.warning(f"停止playwright时出现警告（可忽略）: {str(e)}")
    except Exception as e:
        logger.warning(f"关闭浏览器时出现警告（可忽略）: {str(e)}")
    
    # 等待一段时间确保资源完全释放，对于兴业银行增加等待时间
    if bank_code == "CIB":
        time.sleep(10)
    else:
        time.sleep(5)
    
    # 启动新的浏览器实例
    max_browser_restart_retries = 3
    new_browser = None
    
    for retry in range(max_browser_restart_retries):
        try:
            new_browser = start_browser_with_playwright(
                browser_type,
                user_data_dir,
                bank_code  # 确保传入银行代码
            )
            if new_browser:
                break
        except Exception as e:
            logger.error(f"第 {retry + 1} 次重启浏览器失败: {str(e)}")
            if retry == max_browser_restart_retries - 1:
                raise Exception(f"重启浏览器失败，已重试 {max_browser_restart_retries} 次")
            # 检查是否是异步API错误
            if "Playwright Sync API inside the asyncio loop" in str(e):
                logger.warning("检测到异步API冲突，尝试清理环境...")
                os.system(f"taskkill /f /im {browser_type.value}.exe 2>nul")
                os.system("taskkill /f /im playwright.exe 2>nul")
            time.sleep(10)  # 增加等待时间
    
    return new_browser



import sqlite3
import os
def clear_only_download_records(user_dir=os.path.join(os.getcwd(), "browser","CMB","msedge")):
    db_path = os.path.join(user_dir,"Default", "History")
    if not os.path.exists(db_path):
        return
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("DELETE FROM downloads;")
    conn.commit()
    conn.close()