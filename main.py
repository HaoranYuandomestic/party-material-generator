"""数学学院版入口：只显示数学学院，同时保留多学院配置中的其他学院。"""

from copy import deepcopy
from pathlib import Path
import sys

SOURCE_DIR = Path(__file__).resolve().parent / "src"
if str(SOURCE_DIR) not in sys.path:
    sys.path.insert(0, str(SOURCE_DIR))

import 党员发展材料生成 as generator
import 党员发展材料生成器_GUI as gui


_load_all_colleges = generator.load_college_catalog
_save_all_colleges = generator.save_college_catalog


def load_math_college_catalog():
    colleges = _load_all_colleges()
    math_colleges = [college for college in colleges if college.get("学院名称") == "数学学院"]
    if math_colleges:
        return deepcopy(math_colleges)
    return deepcopy(generator.default_college_catalog())


def save_math_college_catalog(colleges):
    normalized = generator.normalize_college_catalog(colleges)
    math_colleges = [college for college in normalized if college.get("学院名称") == "数学学院"]
    if not math_colleges:
        raise ValueError("数学学院版至少需要保留数学学院。")

    saved_catalog = []
    replaced = False
    for college in _load_all_colleges():
        if college.get("学院名称") == "数学学院":
            if not replaced:
                saved_catalog.append(math_colleges[0])
                replaced = True
        else:
            saved_catalog.append(college)
    if not replaced:
        saved_catalog.insert(0, math_colleges[0])
    _save_all_colleges(saved_catalog)
    return deepcopy(math_colleges)


def choose_math_college():
    college = load_math_college_catalog()[0]
    generator.configure_college(college)
    return college


generator.load_college_catalog = load_math_college_catalog
generator.save_college_catalog = save_math_college_catalog
generator.choose_college = choose_math_college
gui.APP_TITLE = "党员发展材料生成器（数学学院版）"


if __name__ == "__main__":
    gui.main()
