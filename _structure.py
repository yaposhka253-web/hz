# временный скрипт: структура модулей
import re

files = ["launch.pyw", "soft/main.py", "soft/panel_api.py", "soft/octo_api.py",
         "soft/excel_db.py", "soft/logger.py", "soft/module/cookie_robot.py",
         "soft/module/auth_module.py", "soft/module/claim_module.py",
         "soft/module/brand_module.py", "soft/module/sms_manager.py",
         "soft/module/proxy_manager.py", "soft/module/humanizer.py",
         "soft/module/popup_handler.py", "soft/module/error_handler.py",
         "soft/module/manual_recorder.py"]

pat = re.compile(r"^(class |def |    def |        def |import |from )")
with open("_structure.txt", "w", encoding="utf-8") as out:
    for f in files:
        out.write(f"=== {f} ===\n")
        with open(f, encoding="utf-8") as fh:
            for i, line in enumerate(fh, 1):
                if pat.match(line):
                    out.write(f"{i}\t{line.rstrip()}\n")
print("done")
