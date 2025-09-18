# battery_alarm.py
# Battery alarm with tray icon, autostart, and custom sounds
#
# Requirements:
#   pip install psutil simpleaudio pystray pillow pywin32
#
# Build exe:
#   pyinstaller --onefile --noconsole ^
#       --add-data "low_alarm.wav;." ^
#       --add-data "high_alarm.wav;." ^
#       battery_alarm.py

import psutil
import time
import threading
import simpleaudio as sa
import sys
import os
import signal
from pystray import Icon, MenuItem, Menu
from PIL import Image, ImageDraw

# ---------------- SETTINGS ----------------
LOW_THRESHOLD = 20  # %
HIGH_THRESHOLD = 90  # %
POLL_INTERVAL = 5  # seconds

LOW_SOUND_FILE = "low_alarm.wav"
HIGH_SOUND_FILE = "high_alarm.wav"
# ------------------------------------------

# Global state flags
_stop_event = threading.Event()
_low_alarm_running = threading.Event()
_high_alarm_running = threading.Event()


def resource_path(filename: str) -> str:
    """Get absolute path to resource (for PyInstaller + dev)."""
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, filename)
    return os.path.join(os.path.abspath(os.path.dirname(__file__)), filename)


def play_sound_loop(file, running_flag):
    filepath = resource_path(file)
    try:
        wave_obj = sa.WaveObject.from_wave_file(filepath)
    except Exception as e:
        print(f"Error loading sound: {filepath} ({e})")
        return

    # keep looping until stop_event OR running_flag cleared
    while not _stop_event.is_set():
        if running_flag.is_set():
            play_obj = wave_obj.play()
            play_obj.wait_done()
        else:
            time.sleep(0.5)  # pause briefly if alarm not active


def start_low_alarm():
    if _low_alarm_running.is_set():
        return
    _low_alarm_running.set()
    threading.Thread(
        target=play_sound_loop, args=(LOW_SOUND_FILE, _low_alarm_running), daemon=True
    ).start()


def stop_low_alarm():
    _low_alarm_running.clear()


def start_high_alarm():
    if _high_alarm_running.is_set():
        return
    _high_alarm_running.set()
    threading.Thread(
        target=play_sound_loop, args=(HIGH_SOUND_FILE, _high_alarm_running), daemon=True
    ).start()


def stop_high_alarm():
    _high_alarm_running.clear()


def get_battery_info():
    bat = psutil.sensors_battery()
    if bat is None:
        return None
    return int(bat.percent), bool(bat.power_plugged)


def battery_loop():
    last_state = None
    while not _stop_event.is_set():
        info = get_battery_info()
        if info is None:
            print("Could not read battery info. Exiting loop.")
            break
        pct, plugged = info

        if last_state != info:
            print(f"[{time.strftime('%H:%M:%S')}] Battery: {pct}% | Plugged: {plugged}")
            last_state = info

        # ----------------- LOW ALARM -----------------
        if pct <= LOW_THRESHOLD:
            if not plugged:  # battery low and not charging
                if not _low_alarm_running.is_set():
                    stop_high_alarm()
                    start_low_alarm()
            else:  # charger plugged in → stop alarm
                if _low_alarm_running.is_set():
                    stop_low_alarm()

        # ----------------- HIGH ALARM -----------------
        elif pct >= HIGH_THRESHOLD:
            if plugged:  # battery high and still charging
                if not _high_alarm_running.is_set():
                    stop_low_alarm()
                    start_high_alarm()
            else:  # unplug charger → stop alarm
                if _high_alarm_running.is_set():
                    stop_high_alarm()

        # ----------------- NORMAL RANGE -----------------
        else:
            # in between thresholds → stop alarms
            if _low_alarm_running.is_set():
                stop_low_alarm()
            if _high_alarm_running.is_set():
                stop_high_alarm()

        time.sleep(POLL_INTERVAL)


# ---------------- Tray Icon ----------------
def create_icon_image():
    img = Image.new("RGB", (64, 64), (0, 128, 0))
    d = ImageDraw.Draw(img)
    d.rectangle([16, 16, 48, 48], fill=(255, 255, 0))
    d.rectangle([26, 6, 38, 16], fill=(200, 200, 200))  # battery head
    return img


def on_exit(icon, item):
    _stop_event.set()
    stop_low_alarm()
    stop_high_alarm()
    icon.stop()


def tray_thread():
    icon = Icon(
        "BatteryAlarm", create_icon_image(), menu=Menu(MenuItem("Exit", on_exit))
    )
    icon.run()


# ---------------- Auto-start ----------------
def add_to_startup():
    """Add program shortcut to Windows Startup folder."""
    try:
        import win32com.client

        startup_dir = os.path.join(
            os.environ["APPDATA"], r"Microsoft\Windows\Start Menu\Programs\Startup"
        )
        exe_path = sys.argv[0]

        if exe_path.endswith(".exe"):  # only register when running as exe
            shortcut_path = os.path.join(startup_dir, "BatteryAlarm.lnk")
            if not os.path.exists(shortcut_path):
                shell = win32com.client.Dispatch("WScript.Shell")
                shortcut = shell.CreateShortcut(shortcut_path)
                shortcut.TargetPath = exe_path
                shortcut.WorkingDirectory = os.path.dirname(exe_path)
                shortcut.IconLocation = exe_path
                shortcut.save()
                print("Added BatteryAlarm to startup.")
    except Exception as e:
        print(f"Could not add to startup: {e}")


# ---------------- Main ----------------
def main():
    add_to_startup()  # ensure autostart shortcut exists
    threading.Thread(target=tray_thread, daemon=True).start()
    battery_loop()


def handle_sigterm(_signum, _frame):
    _stop_event.set()


if __name__ == "__main__":
    signal.signal(signal.SIGTERM, handle_sigterm)
    try:
        main()
    except KeyboardInterrupt:
        _stop_event.set()
