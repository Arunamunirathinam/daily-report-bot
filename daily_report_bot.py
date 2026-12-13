
import pyautogui
import pyperclip
import subprocess
import time
import os
from datetime import datetime

# -------------------------------
# 1. PROJECT CONFIGURATION
# -------------------------------

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 1

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))

today = datetime.now()
date_string = today.strftime("%Y-%m-%d")
time_string = today.strftime("%Y-%m-%d %H:%M:%S")

excel_filename = f"daily_report_{date_string}.xlsx"
screenshot_filename = f"daily_report_{date_string}.png"

excel_path = os.path.join(PROJECT_DIR, excel_filename)
screenshot_path = os.path.join(PROJECT_DIR, screenshot_filename)



# -------------------------------
# 2. OPEN CHROME AND FETCH WEATHER
# -------------------------------

print("Opening Google Chrome...")

subprocess.Popen(["open", "-a", "Google Chrome"])
time.sleep(5)

weather_url = "https://wttr.in/Apex?format=3"

# Navigate to the weather website
pyautogui.hotkey("command", "l")
pyperclip.copy(weather_url)
pyautogui.hotkey("command", "v")
pyautogui.press("enter")

print("Loading weather website...")
time.sleep(15)

# Click inside the webpage, not the address bar
screen_width, screen_height = pyautogui.size()
pyautogui.click(screen_width // 2, screen_height // 2)

time.sleep(2)

# Select and copy webpage text
pyautogui.hotkey("command", "a")
pyautogui.hotkey("command", "c")
time.sleep(2)

weather_data = pyperclip.paste().strip()

# Check whether the URL was copied instead of weather data
if weather_data == weather_url or not weather_data:
    raise Exception(
        "Weather data was not copied. "
        "Check Chrome and try again."
    )

print("Weather fetched:", weather_data)


# -------------------------------
# 3. PREPARE REPORT DATA
# -------------------------------

headers = ["Date & Time", "Fetched Data", "Comment"]

comment = "Daily weather update for operations."

row = [
    time_string,
    weather_data,
    comment
]

report_data = (
    "\t".join(headers)
    + "\n"
    + "\t".join(row)
)


# -------------------------------
# 4. OPEN MICROSOFT EXCEL
# -------------------------------

print("Opening Microsoft Excel...")

subprocess.Popen(["open", "-a", "Microsoft Excel"])
time.sleep(8)

# Create a new workbook
pyautogui.hotkey("command", "n")
time.sleep(4)

# Copy report data and paste into Excel
pyperclip.copy(report_data)

pyautogui.hotkey("command", "v")
time.sleep(3)


# -------------------------------
# 5. SAVE EXCEL FILE
# -------------------------------

print("Saving Excel report...")

pyautogui.hotkey("command", "shift", "s")
time.sleep(3)

# Open the Go to Folder dialog
pyautogui.hotkey("command", "shift", "g")
time.sleep(2)

pyperclip.copy(PROJECT_DIR)
pyautogui.hotkey("command", "v")
pyautogui.press("enter")
time.sleep(3)

# Enter filename in the Save As dialog
pyautogui.hotkey("command", "a")
pyperclip.copy(excel_filename)
pyautogui.hotkey("command", "v")
pyautogui.press("enter")

time.sleep(5)

# Handle a possible file format confirmation
# (Excel may display this depending on its settings)


# -------------------------------
# 6. TAKE SCREENSHOT
# -------------------------------

print("Taking screenshot...")

time.sleep(3)

pyautogui.screenshot().save(screenshot_path)


# -------------------------------
# 7. COMPLETION
# -------------------------------

print("\nDaily report completed successfully!")

print("Excel file:", excel_path)
print("Screenshot:", screenshot_path)
print("Weather:", weather_data)
