import pyautogui
import pyperclip
import pyscreeze
import openpyxl
from datetime import datetime
import os
import time
import subprocess
import webbrowser
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.5
print("STEP 1:Open the Chrome Browser and navigate to desired website")
time.sleep(2)
website_url = "https://www.accuweather.com/en/in/chennai/206671/current-weather/206671"
webbrowser.open(website_url)
time.sleep(2)
print("STEP 2:Copy the important piece of information from the page")
for _ in range(45):
    pyautogui.press("tab")
    time.sleep(0.5)
    
pyautogui.hotkey("shift","right")
pyautogui.hotkey("ctrl", "c")
time.sleep(1)

weather_data = pyperclip.paste()

if not weather_data:
    weather_data = "Weather data not copied"
else:
        print(f"✅ Success! Captured data: {weather_data}")
    
print("STEP 3:open xl and append new rows and save")
ws=openpyxl.Workbook()
ws.active.title="Daily Report"
ws.active.append(["Date & Time", "Weather Data", "Comment"])
current_dt = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
ws.active.append([current_dt, weather_data, "Good for outdoor activities"])
today = datetime.now().strftime("%Y-%m-%d")
file_name = f"daily_report_{today}.xlsx"
ws.save(file_name)

print("STEP 4:Take screenshot of XL and save it")
os.startfile(file_name)
time.sleep(8)
screenshot_name = f"daily_report_{today}.png"
pyautogui.screenshot(screenshot_name)
print(f"Excel File: {file_name}")
print(f"Screenshot: {screenshot_name}")

