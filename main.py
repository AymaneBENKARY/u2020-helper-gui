import os
import sys
from PySide6 import QtCore
from playwright.sync_api import sync_playwright
import requests
import time
import json
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QPixmap, QFont
from PySide6.QtWidgets import QApplication, QSplashScreen
from widget import Widget


def main():
    app = QApplication(sys.argv)

    main_window = None

    def get_base_dir():
            if getattr(sys, 'frozen', False):
                # Running as compiled exe
                return os.path.dirname(sys.executable)
            else:
                # Running from IDE
                return os.path.dirname(os.path.abspath(__file__))

    base_path = get_base_dir()
    splash_path = os.path.join(base_path, 'splash.png')
    splash_pix = QPixmap(splash_path)
    splash_pix = splash_pix.scaled(600, 400, QtCore.Qt.KeepAspectRatio)
    splash = QSplashScreen(splash_pix)
    splash.setFont(QFont("Helvetica", 20))
    splash.showMessage("Loading...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)
    splash.show()

    def login_logic():

        splash.showMessage("Starting Login process...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)

        def login_and_save_cookies(username, password):

                with sync_playwright() as p:

                    chromium_path = os.path.join(os.path.expanduser("~"), r"C:\Path\to\chrome.exe")

                    splash.showMessage("Opening browser...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)
                    browser = p.chromium.launch(executable_path=chromium_path)
                    context = browser.new_context(ignore_https_errors=True)
                    page = context.new_page()

                    splash.showMessage("Navigating to page...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)
                    page.goto("https://login.page")

                    splash.showMessage("Filling login info...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)
                    page.locator("input[placeholder='Username']").fill(username)
                    page.locator("input[placeholder='Password']").fill(password)
                    page.locator("span[id='submitDataverify']").click()

                    splash.showMessage("Waiting for home page...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)
                    page.wait_for_url('https://home.page')

                    splash.showMessage("Getting cookies...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)

                    cookies = context.cookies()

                    splash.showMessage("Saving cookies...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)

                    exe_base_path = get_base_dir()
                    U2020_cookies_path = os.path.join(exe_base_path, "U2020_cookies.json")
                    with open(U2020_cookies_path, "w") as f:
                        json.dump(cookies, f, indent=2)

                    browser.close()

        def load_cookies_to_session(session_to_load):

            splash.showMessage("Loading Cookies...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)

            U2020_base_path = get_base_dir()
            U2020_cookies_path = os.path.join(U2020_base_path, "U2020_cookies.json")
            with open(U2020_cookies_path, "r") as f:
                cookies = json.load(f)

            session_to_load.headers.update(
                {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'})
            for cookie in cookies:
                session_to_load.cookies.set(cookie["name"], cookie["value"], domain="U2020_domain")

        def test_login_state(session_to_test):

            splash.showMessage("Login Test...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)

            load_cookies_to_session(session_to_test)

            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:145.0) Gecko/20100101 Firefox/145.0',
                'Accept': 'application/json',
                'Accept-Language': 'en-US,en;q=0.5',
                'Referer': 'https://U2020_domain',
                'X-Requested-With': 'XMLHttpRequest',
                'X-Uni-Crsf-Token': '.....',
                'x-user-id': '1012',
                'X-Non-Renewal-Session': 'true',
                'Connection': 'keep-alive',
                'Sec-Fetch-Dest': 'empty',
                'Sec-Fetch-Mode': 'cors',
                'Sec-Fetch-Site': 'same-origin',
                'Priority': 'u=4',
            }
            response = session_to_test.get('https://profile.page', headers=headers,
                                           verify=False)

            if response.status_code == 200:
                return True
            else:
                return False


        main_session = requests.Session()
        login_state = test_login_state(main_session)

        my_username = "..."
        my_password = "..."


        if login_state:
            splash.showMessage("Already logged in", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)
            splash.showMessage("All done", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)


        else:
            splash.showMessage("Starting Login process...", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)
            login_and_save_cookies(my_username, my_password)
            time.sleep(2)
            load_cookies_to_session(main_session)
            splash.showMessage("All done", Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignCenter, Qt.GlobalColor.white)

        nonlocal main_window
        main_window = Widget(logged_session=main_session)

        main_window.show()
        splash.finish(main_window)

    QTimer.singleShot(100, login_logic)

    sys.exit(app.exec())


if __name__ == '__main__':
    main()