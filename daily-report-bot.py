import pyautogui
import pyperclip
import time
import os
from datetime import datetime

# -----------------------------------------
# CONFIGURATION
# -----------------------------------------

# Website to collect weather information
WEATHER_URL = "https://wttr.in/Chennai?format=3"

# Folder where output files will be saved
OUTPUT_FOLDER = os.getcwd()

# PyAutoGUI safety settings
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 1

# Generate today's date and time automatically
now = datetime.now()
current_date = now.strftime("%Y-%m-%d")
current_time = now.strftime("%H:%M:%S")
date_time = now.strftime("%Y-%m-%d %H:%M:%S")

# Output file names
excel_file = os.path.join(
    OUTPUT_FOLDER,
    f"daily_report_{current_date}.xlsx"
)

screenshot_file = os.path.join(
    OUTPUT_FOLDER,
    f"daily_report_{current_date}.png"
)
# -----------------------------------------
# STEP 1: OPEN CHROME
# -----------------------------------------

print("Step 1: Opening Google Chrome...")

pyautogui.hotkey("win")
time.sleep(2)

pyautogui.typewrite("chrome")
pyautogui.press("enter")

time.sleep(6)

# -----------------------------------------
# STEP 2: OPEN WEATHER WEBSITE
# -----------------------------------------

print("Step 2: Opening weather website...")

pyautogui.hotkey("ctrl", "l")
pyperclip.copy(WEATHER_URL)
pyautogui.hotkey("ctrl", "v")
pyautogui.press("enter")

time.sleep(5)
# -----------------------------------------
# STEP 3: COPY WEATHER INFORMATION
# -----------------------------------------

print("Step 3: Copying weather information...")

pyautogui.hotkey("ctrl", "a")
pyautogui.hotkey("ctrl", "c")

time.sleep(2)

weather_data = pyperclip.paste().strip()

if not weather_data:
    raise RuntimeError("Could not copy weather information.")

# Keep the first line of the copied page
weather_data = weather_data.splitlines()[0].strip()

print("Weather Information:", weather_data)
# -----------------------------------------
# STEP 4: PREPARE REPORT DATA
# -----------------------------------------

print("Step 4: Preparing daily report...")

comment = "Weather update collected successfully"

# Create Excel data with headings and one report row
report_data = (
    "Date & Time\tWeather Information\tComment\n"
    f"{date_time}\t{weather_data}\t{comment}"
)

pyperclip.copy(report_data)


# -----------------------------------------
# STEP 5: OPEN MICROSOFT EXCEL
# -----------------------------------------

print("Step 5: Opening Microsoft Excel...")

pyautogui.hotkey("win")
time.sleep(2)

pyautogui.typewrite("excel")
pyautogui.press("enter")

time.sleep(10)
# -----------------------------------------
# STEP 6: ENTER DATA INTO EXCEL
# -----------------------------------------

print("Step 6: Entering report into Excel...")

# Maximize Excel
pyautogui.hotkey("win", "up")
time.sleep(2)

# Select cell A1 and paste the report
pyautogui.press("esc")
pyautogui.hotkey("ctrl", "home")

pyautogui.hotkey("ctrl", "v")

time.sleep(4)

# Adjust column widths
pyautogui.hotkey("ctrl", "a")
pyautogui.hotkey("alt", "h")
pyautogui.hotkey("o", "i")

time.sleep(2)
# -----------------------------------------
# STEP 7: SAVE EXCEL FILE
# -----------------------------------------

print("Step 7: Saving Excel file...")

# F12 opens Save As in desktop Excel
pyautogui.press("f12")
time.sleep(4)

# Enter the full file path
pyperclip.copy(excel_file)
pyautogui.hotkey("ctrl", "a")
pyautogui.hotkey("ctrl", "v")
pyautogui.press("enter")

time.sleep(5)

# If Excel asks to confirm the file format, accept it
pyautogui.press("enter")
time.sleep(2)


# -----------------------------------------
# STEP 8: TAKE SCREENSHOT
# -----------------------------------------

print("Step 8: Taking Excel screenshot...")

# Save screenshot of the completed Excel sheet
pyautogui.screenshot().save(screenshot_file)

print("Screenshot saved:", screenshot_file)


# -----------------------------------------
# COMPLETED
# -----------------------------------------

print("\n--------------------------------")
print("DAILY REPORT AUTOMATION COMPLETED")
print("--------------------------------")

print("Date and Time:", date_time)
print("Weather:", weather_data)
print("Excel File:", excel_file)
print("Screenshot:", screenshot_file)

print("\nAll tasks completed successfully!")


