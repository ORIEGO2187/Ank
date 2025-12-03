import streamlit as st
import json
import os
import re
from re import Match, Pattern
import random
from docx import Document
from docx.shared import Pt
from PIL import Image
import base64
from io import BytesIO
from typing import Any, Optional, Dict, List, Tuple, Callable

# ===================== 常量定义 =====================
DATA_DIR = "ank_data"
CONTENT_FILE = os.path.join(DATA_DIR, "edit_content.json")
CHAR_CARDS_FILE = os.path.join(DATA_DIR, "char_cards.json")
SETTINGS_FILE = os.path.join(DATA_DIR, "settings.json")
DICE_GIRLS_FILE = os.path.join(DATA_DIR, "dice_girls.json")
WORKS_FILE = os.path.join(DATA_DIR, "works.json")
DEFAULT_DICE_GIRL_ID = "default"
DEFAULT_WORK_ID = "default_work"


class DataManager:
    """数据管理类，负责所有数据的加载、保存和初始化"""

    @staticmethod
    def init_data() -> None:
        """初始化数据文件，检查并创建缺失的JSON配置/内容文件。

        创建ank_data目录下的edit_content.json、char_cards.json、settings.json文件，
        若文件已存在则不进行操作；若不存在则创建并写入初始默认数据。

        Args:
            None

        Returns:
            None

        Notes:
            - 该函数会创建5个JSON文件：内容文件、人物卡文件、设置文件、骰娘数据文件和作品文件
            - 所有文件都使用UTF-8编码并设置indent=2以保证可读性
            - 默认骰娘数据包含基本台词和介绍
            - 默认作品包含初始内容
        """
        if not os.path.exists(CONTENT_FILE):
            with open(CONTENT_FILE, "w", encoding="utf-8") as f:
                json.dump(
                    {"text": "", "img_marks": {}}, f, ensure_ascii=False, indent=2
                )

        if not os.path.exists(CHAR_CARDS_FILE):
            with open(CHAR_CARDS_FILE, "w", encoding="utf-8") as f:
                json.dump({}, f, ensure_ascii=False, indent=2)

        if not os.path.exists(SETTINGS_FILE):
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "font_name": "宋体",
                        "font_size": 12,
                        "selected_dice_girl": DEFAULT_DICE_GIRL_ID,
                        "success_symbol": "✅",
                        "failure_symbol": "❌",
                        "normal_symbol": "➡️",
                    },
                    f,
                    ensure_ascii=False,
                    indent=2,
                )

        if not os.path.exists(DICE_GIRLS_FILE):
            with open(DICE_GIRLS_FILE, "w", encoding="utf-8") as f:
                default_dice_girl = {
                    DEFAULT_DICE_GIRL_ID: {
                        "name": "默认骰娘",
                        "description": "基础骰娘，提供中立的骰子服务",
                        "avatar": "",
                        "lines": {
                            "normal": "掷骰完成~",
                        },
                    }
                }
                json.dump(default_dice_girl, f, ensure_ascii=False, indent=2)

        if not os.path.exists(WORKS_FILE):
            with open(WORKS_FILE, "w", encoding="utf-8") as f:
                default_work = {
                    DEFAULT_WORK_ID: {
                        "name": "默认作品",
                        "content": {"text": "", "img_marks": {}},
                    }
                }
                json.dump(default_work, f, ensure_ascii=False, indent=2)

    @staticmethod
    def load_data(file_path: str) -> Any:
        """从指定路径加载JSON格式的数据文件。

        Args:
            file_path: str - JSON文件的路径

        Returns:
            Any - JSON文件反序列化后的Python对象（字典/列表等）

        Notes:
            使用UTF-8编码读取文件，确保中文等非ASCII字符正常加载
            该函数是数据持久化的核心，用于读取所有配置和内容数据
        """
        with open(file_path, "r", encoding="utf-8") as f:
            return json.load(f)

    @staticmethod
    def save_data(file_path: str, data: Any) -> None:
        """将数据以JSON格式保存到指定路径。

        Args:
            file_path: str - 保存JSON文件的目标路径
            data: Any - 要序列化保存的Python对象（字典/列表等可JSON序列化的数据）

        Returns:
            None

        Notes:
            - 使用UTF-8编码写入文件，支持中文等非ASCII字符
            - 设置indent=2格式化输出，提升文件可读性
            - ensure_ascii=False保留原始字符编码，避免中文转义
            - 该函数是数据持久化的核心，用于保存所有配置和内容数据
        """
        with open(file_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)


class SessionManager:
    """会话状态管理类，负责Streamlit session_state的初始化和更新"""

    @staticmethod
    def init_session_state() -> None:
        """初始化Streamlit session_state变量
        Args:
            None
        Returns:
            None
        Notes:
            - 初始化字体配置、当前页面、选中的骰娘和符号配置
            - 确保应用状态的一致性和持久性
        """
        settings = DataManager.load_data(SETTINGS_FILE)

        if "font_config" not in st.session_state:
            st.session_state.font_config = {
                "font_name": settings["font_name"],
                "font_size": settings["font_size"],
            }
        if "current_page" not in st.session_state:
            st.session_state.current_page = "创作区"
        if "selected_dice_girl" not in st.session_state:
            st.session_state.selected_dice_girl = settings.get(
                "selected_dice_girl", DEFAULT_DICE_GIRL_ID
            )
        if "current_work_id" not in st.session_state:
            st.session_state.current_work_id = DEFAULT_WORK_ID
        if "symbols" not in st.session_state:
            st.session_state.symbols = {
                "success": settings.get("success_symbol", "✅"),
                "failure": settings.get("failure_symbol", "❌"),
                "normal": settings.get("normal_symbol", "➡️"),
            }
        if "dice_girl_id" not in st.session_state:
            st.session_state.dice_girl_id = DEFAULT_DICE_GIRL_ID

    @staticmethod
    def update_font_settings() -> None:
        """回调函数：更新字体设置并保存到文件

        Args:
            None

        Returns:
            None

        Notes:
            - 从session_state获取字体配置
            - 更新settings中的字体设置
            - 保存到settings.json文件
            - 该函数通过on_change事件触发
        """
        settings = DataManager.load_data(SETTINGS_FILE)
        settings["font_name"] = st.session_state.font_config["font_name"]
        settings["font_size"] = st.session_state.font_config["font_size"]
        DataManager.save_data(SETTINGS_FILE, settings)

    @staticmethod
    def update_symbol_settings() -> None:
        """回调函数：更新符号设置并保存到文件

        Args:
            None

        Returns:
            None

        Notes:
            - 从session_state获取符号配置
            - 更新settings中的符号设置
            - 保存到settings.json文件
            - 该函数通过on_change事件触发
        """
        settings = DataManager.load_data(SETTINGS_FILE)
        settings["success_symbol"] = st.session_state.symbols["success"]
        settings["failure_symbol"] = st.session_state.symbols["failure"]
        settings["normal_symbol"] = st.session_state.symbols["normal"]
        DataManager.save_data(SETTINGS_FILE, settings)


class DiceGirlManager:
    """骰娘管理类，负责骰娘相关的操作"""

    @staticmethod
    def save_selected_dice_girl(girl_id: Optional[str]) -> None:
        """保存选中的骰娘ID到设置文件

        Args:
            girl_id: str - 选中的骰娘唯一标识ID，可以为None

        Returns:
            None

        Notes:
            - 如果传入None，则使用默认骰娘ID
            - 更新settings和session_state中的选中骰娘
            - 保存设置到文件
            - 该函数用于切换和保存当前使用的骰娘
        """
        settings = DataManager.load_data(SETTINGS_FILE)
        selected_id = girl_id or DEFAULT_DICE_GIRL_ID
        settings["selected_dice_girl"] = selected_id
        st.session_state.selected_dice_girl = selected_id
        DataManager.save_data(SETTINGS_FILE, settings)

    @staticmethod
    def delete_dice_girl(girl_id: str) -> None:
        """删除指定ID的骰娘

        Args:
            girl_id: str - 要删除的骰娘ID

        Returns:
            None

        Notes:
            - 不能删除默认骰娘
            - 如果删除的是当前选中的骰娘，会自动切换到默认骰娘
            - 保存更新后的骰娘数据
            - 显示成功提示并重新运行应用
            - 该函数通过按钮点击触发
        """
        dice_girls = DataManager.load_data(DICE_GIRLS_FILE)
        if girl_id in dice_girls and girl_id != DEFAULT_DICE_GIRL_ID:
            girl_name: Any = dice_girls[girl_id].get("name", girl_id)
            del dice_girls[girl_id]
            DataManager.save_data(DICE_GIRLS_FILE, dice_girls)
            if st.session_state.selected_dice_girl == girl_id:
                DiceGirlManager.save_selected_dice_girl(DEFAULT_DICE_GIRL_ID)
            st.success(f"已删除骰娘：{girl_name}")
            st.rerun()
        else:
            st.error(f"无法删除骰娘「{girl_id}」（可能是默认骰娘或不存在）")

    @staticmethod
    def get_dice_girl_line(result_type: str = "normal") -> str:
        """获取当前选中骰娘的投掷台词
        Args:
            result_type: str - 结果类型（默认为"normal"，仅用于获取投掷台词）
        Returns:
            str: 骰娘的投掷台词，若无则返回默认文本
        Notes:
            - 该函数用于获取骰娘在投掷骰子时的对话文本
        """
        dice_girls = DataManager.load_data(DICE_GIRLS_FILE)
        selected_id = st.session_state.selected_dice_girl or DEFAULT_DICE_GIRL_ID
        dice_girl = dice_girls.get(
            selected_id, dice_girls.get(DEFAULT_DICE_GIRL_ID, {})
        )
        lines = dice_girl.get("lines", {})
        return lines.get("normal", "掷骰完成~")

    @staticmethod
    def get_dice_girl_avatar_html(
        girl_id: Optional[str], size: Optional[int] = None
    ) -> str:
        """生成骰娘头像的HTML代码

        Args:
            girl_id: Optional[str] - 骰娘ID，可以为None（此时使用默认骰娘）
            size: Optional[int] - 头像尺寸（像素），默认使用字体大小

        Returns:
            str: 包含头像的HTML代码，无头像则返回空字符串

        Notes:
            - 头像以Base64编码存储在dice_girls数据中
            - 生成的HTML包含样式设置：圆形边框、内边距和垂直对齐
            - 如果没有头像，返回空字符串
            - 该函数用于在界面上显示骰娘头像
        """
        dice_girls = DataManager.load_data(DICE_GIRLS_FILE)
        selected_id: str = girl_id or DEFAULT_DICE_GIRL_ID
        dice_girl: Any = dice_girls.get(
            selected_id, dice_girls.get(DEFAULT_DICE_GIRL_ID, {})
        )
        avatar_base64: Any = dice_girl.get("avatar", "")
        if not avatar_base64:
            return ""

        size = size or st.session_state.font_config["font_size"]
        return f'<img src="data:image/png;base64,{avatar_base64}" style="width: {size}px; height: {size}px; vertical-align: middle; margin-right: 8px; border-radius: 4px;">'


class WorkManager:
    """作品管理类，负责作品相关的操作"""

    @staticmethod
    def delete_work(work_id: str) -> None:
        """删除指定ID的作品

        Args:
            work_id: str - 要删除的作品ID

        Returns:
            None

        Notes:
            - 不能删除默认作品
            - 如果删除的是当前选中的作品，会自动切换到默认作品
            - 保存更新后的作品数据
            - 显示成功提示并重新运行应用
            - 该函数通过按钮点击触发
        """
        works = DataManager.load_data(WORKS_FILE)
        if work_id in works and work_id != DEFAULT_WORK_ID:
            work_name: Any = works[work_id].get("name", work_id)
            del works[work_id]
            DataManager.save_data(WORKS_FILE, works)
            if st.session_state.current_work_id == work_id:
                st.session_state.current_work_id = DEFAULT_WORK_ID
            st.success(f"已删除作品：{work_name}")
            st.rerun()
        else:
            st.error(f"无法删除作品「{work_id}」（可能是默认作品或不存在）")

    @staticmethod
    def switch_work(work_id: str | None) -> None:
        """切换到指定ID的作品

        Args:
            work_id: str - 要切换到的作品ID

        Returns:
            None

        Notes:
            - 更新session_state中的当前作品ID
            - 更新编辑内容
            - 该函数通过选择作品触发
        """
        works = DataManager.load_data(WORKS_FILE)
        if work_id and work_id in works:
            st.session_state.current_work_id = work_id
        else:
            st.session_state.current_work_id = DEFAULT_WORK_ID

    @staticmethod
    def add_img_mark() -> None:
        """处理图片上传并插入图片标记到编辑内容中，同时将图片转为Base64编码存储

        Args:
            None

        Returns:
            None

        Side Effects:
            - 从st.session_state["img_uploader"]读取上传的图片
            - 修改works[current_work_id]["content"]["img_marks"]和works[current_work_id]["content"]["text"]
            - 通过save_data()将更新后的内容保存到WORKS_FILE
            - 使用Streamlit显示警告/成功提示信息
            - 重新运行Streamlit应用以刷新界面

        Notes:
            - 生成[IMG-序号]格式的唯一图片标记来标记文本中的图片位置
            - 图片以Base64字符串存储以兼容JSON序列化
            - 该函数通过"插入图片标记"按钮触发
        """
        img_file: Any | None = st.session_state.get("img_uploader")
        if not img_file:
            st.warning("请先选择要上传的图片！")
            return

        works = DataManager.load_data(WORKS_FILE)
        current_work_id = st.session_state.current_work_id
        if current_work_id not in works:
            st.error(f"作品「{current_work_id}」不存在")
            return

        mark_id: int = len(works[current_work_id]["content"]["img_marks"]) + 1
        img_mark: str = f"[IMG-{mark_id}]"
        img_base64: str = base64.b64encode(img_file.read()).decode("utf-8")

        works[current_work_id]["content"]["img_marks"][img_mark] = img_base64
        works[current_work_id]["content"]["text"] += f"{img_mark}"
        DataManager.save_data(WORKS_FILE, works)

        st.success(f"已插入图片标记：{img_mark}，可将标记移动到文本任意位置")
        st.rerun()


class CharacterCardManager:
    """人物卡管理类，负责人物卡相关的操作"""

    @staticmethod
    def delete_character_card(card_id: str) -> None:
        """删除指定ID的人物卡

        Args:
            card_id: str - 要删除的人物卡ID

        Returns:
            None

        Notes:
            - 从char_cards中删除指定ID的人物卡
            - 保存更新后的人物卡数据
            - 显示成功提示并重新运行应用
            - 该函数通过按钮点击触发
        """
        char_cards = DataManager.load_data(CHAR_CARDS_FILE)
        if card_id in char_cards:
            card_name: Any = char_cards[card_id].get("name", card_id)
            del char_cards[card_id]
            DataManager.save_data(CHAR_CARDS_FILE, char_cards)
            st.success(f"已删除人物卡「{card_name}」")
            st.rerun()
        else:
            st.error(f"人物卡「{card_id}」不存在")


class DiceEngine:
    """骰子引擎类，负责骰子表达式的解析和计算"""

    @staticmethod
    def parse_dice_detail(expr: str) -> Tuple[int, List[str], Optional[int]]:
        """解析骰子表达式并返回详细结果，不进行比较操作

        Args:
            expr: str - 骰子表达式，支持格式如 "3d6", "n2d6{m:3}", "d4+2" 等

        Returns:
            Tuple[int, List[str], Optional[int]] - (总结果, 详细步骤列表, 骰子面数)
            - 总结果：骰子表达式计算后的整数值
            - 详细步骤列表：包含每一步计算过程的字符串列表
            - 骰子面数：表达式中出现的最大骰子面数（如6、20等），若无骰子则为None

        Notes:
            - 该函数处理不含比较操作（如d6>5）的骰子表达式
            - 支持嵌套表达式（如 (3d6+2) * d4）
            - 支持大括号多骰子操作（如 max{3d6,2d4}）
            - 支持骰子修饰符：
                * n：无重复骰点（n2d6 表示从6个面中不重复抽取2个）
                * {m:值}：地板修饰（骰子结果不低于指定值）
                * {l:值}：天花板修饰（骰子结果不高于指定值）
            - 详细步骤包含：
                * 原始骰子表达式（如 "3d6"）
                * 骰子投掷结果（如 "[2,5,3]"）
                * 修饰后结果（如 "→ [2,5,3]"）
                * 计算过程（如 "2+5+3=10"）
            - 若表达式包含无效操作（如无重复骰点数量超过面数），会显示错误提示（st.error）并返回总结果0
            - 骰子面数返回的是表达式中最后出现的骰子面数（非最大面数）
            - 该函数是骰子系统的核心解析函数，用于生成详细的投掷过程
        """
        dice_detail: list[str] = []
        total: int = 0
        dice_sides: Optional[int] = None
        detail: Optional[str] = None
        result: int | None = None

        def replace_nested(match: Match[str]) -> str:
            inner_expr: str | Any = match.group(1)
            inner_total: int
            inner_detail: list[str]
            inner_total, inner_detail, inner_sides = DiceEngine.parse_dice_detail(
                inner_expr
            )
            for detail in inner_detail:
                if detail not in dice_detail:
                    dice_detail.append(detail)
            return str(inner_total)

        expr = re.sub(r"\(([^()]+)\)", replace_nested, expr.strip())

        def find_balanced_braces(
            expr: str, start_idx: int
        ) -> Optional[Tuple[int, int]]:
            """查找匹配的平衡大括号"""
            if start_idx >= len(expr) or expr[start_idx] != "{":
                return None

            depth = 1
            for i in range(start_idx + 1, len(expr)):
                if expr[i] == "{":
                    depth += 1
                elif expr[i] == "}":
                    depth -= 1
                    if depth == 0:
                        return start_idx, i
            return None

        i = 0
        new_expr: str = expr
        while i < len(expr):
            if (
                expr[i : i + 3] in ["max", "min"]
                and i + 3 < len(expr)
                and expr[i + 3] == "{"
            ):
                op_type: str = expr[i : i + 3]
                brace_range: Tuple[int, int] | None = find_balanced_braces(expr, i + 3)
                if brace_range:
                    start, end = brace_range
                    inner_expr: str = expr[start + 1 : end]

                    inner_exprs = [
                        e.strip() for e in inner_expr.split(",") if e.strip()
                    ]
                    all_inner_values: list[int] = []
                    inner_detail_steps = []

                    for ie in inner_exprs:
                        dice_pattern: Pattern[str] = re.compile(r"(n)?(\d*)d(\d+)")
                        dice_match: Match[str] | None = dice_pattern.match(ie)

                        if dice_match:
                            has_no_dup: str | Any = dice_match.group(1)
                            dice_count: str | Any = dice_match.group(2)
                            dice_sides_val: int = int(dice_match.group(3))

                            if not dice_count:
                                dice_count = 1
                            else:
                                dice_count = int(dice_count)

                            if has_no_dup:
                                if dice_count > dice_sides_val:
                                    st.error(
                                        f"无重复骰点错误：数量{dice_count}不能超过面数{dice_sides_val}！"
                                    )
                                    return 0, [], None
                                rolls: list[int] = random.sample(
                                    range(1, dice_sides_val + 1), dice_count
                                )
                            else:
                                rolls = [
                                    random.randint(1, dice_sides_val)
                                    for _ in range(dice_count)
                                ]

                            rolls_str: str = ",".join(map(str, rolls))
                            dice_detail.append(f"{ie} = [{rolls_str}]")
                            all_inner_values.extend(rolls)
                        else:
                            inner_total, inner_detail, inner_sides = (
                                DiceEngine.parse_dice_detail(ie)
                            )
                            all_inner_values.append(inner_total)
                            inner_detail_steps.extend(inner_detail)

                    for step in inner_detail_steps:
                        if step not in dice_detail:
                            dice_detail.append(step)

                    rolls_str = ",".join(map(str, all_inner_values))
                    if op_type == "max":
                        result = max(all_inner_values)
                        detail = f"{op_type}{{{inner_expr}}} = {op_type}{{{rolls_str}}} = {result}"
                    elif op_type == "min":
                        result = min(all_inner_values)
                        detail = f"{op_type}{{{inner_expr}}} = {op_type}{{{rolls_str}}} = {result}"

                    if detail not in dice_detail:
                        dice_detail.append(detail)

                    new_expr = new_expr.replace(
                        f"{op_type}{{{inner_expr}}}", str(result), 1
                    )
                    i = end + 1
                    continue
            i += 1

        expr = new_expr

        expr = re.sub(r"(?<!\d)(?<!n)d(\d+)", r"1d", expr)

        terms = []
        current_sign = "+"
        current_term = ""

        for char in expr:
            if char in "+-":
                if current_term:
                    terms.append((current_sign, current_term))
                    current_term = ""
                current_sign = char
            else:
                current_term += char

        if current_term:
            terms.append((current_sign, current_term))
        elif expr and expr[0] in "+-":
            terms.append((expr[0], ""))

        if not terms:
            return 0, [], None

        if terms[0][0] not in "+-":
            terms = [("+", terms[0][0])] + terms[1:]

        term_values = []
        term_descriptions = []

        for sign, term in terms:
            factors = term.split("*")
            factor_values = []
            factor_descriptions = []

            for factor in factors:
                factor = factor.strip()
                if not factor:
                    continue

                dice_pattern = re.compile(
                    r"(n)?(\d+)d(\d+)([+-]\d+)?(?:\{m:(\d+)\})?(?:\{l:(\d+)\})?"
                )
                dice_match = dice_pattern.fullmatch(factor)

                if dice_match:
                    (
                        has_no_dup,
                        dice_count_str,
                        dice_sides_str,
                        mod_part,
                        floor_k,
                        limit_k,
                    ) = dice_match.groups()
                    dice_count = int(dice_count_str) if dice_count_str else 1
                    dice_sides = int(dice_sides_str)
                    mod = int(mod_part) if mod_part else 0

                    if has_no_dup:
                        if dice_count > dice_sides:
                            st.error(
                                f"无重复骰点错误：数量{dice_count}不能超过面数{dice_sides}！"
                            )
                            return 0, [], None
                        rolls = random.sample(range(1, dice_sides + 1), dice_count)
                    else:
                        rolls = [
                            random.randint(1, dice_sides) for _ in range(dice_count)
                        ]

                    original_rolls = rolls.copy()
                    floor_k_int = int(floor_k) if floor_k else None
                    limit_k_int = int(limit_k) if limit_k else None

                    if floor_k_int is not None:
                        rolls = [max(roll, floor_k_int) for roll in rolls]

                    if limit_k_int is not None:
                        rolls = [min(roll, limit_k_int) for roll in rolls]

                    base_val = sum(rolls) + mod
                    dice_val = base_val

                    rolls_str = ",".join(map(str, original_rolls))
                    modified_rolls_str = ",".join(map(str, rolls))
                    prefix_str = "n" if has_no_dup else ""
                    mod_str = mod_part or ""
                    suffix_str = (f"{{m:{floor_k}}}" if floor_k else "") + (
                        f"{{l:{limit_k}}}" if limit_k else ""
                    )

                    detail_str = f"{prefix_str}{dice_count}d{dice_sides}"
                    if mod_str:
                        detail_str += mod_str
                    detail_str += suffix_str

                    full_detail = f"{detail_str} = [{rolls_str}]"

                    if (
                        floor_k is not None or limit_k is not None
                    ) and original_rolls != rolls:
                        full_detail += f" → [{modified_rolls_str}]"

                    if dice_count > 1:
                        rolls_sum_str = "+".join(map(str, rolls))
                        full_detail += f" = {rolls_sum_str}"

                    if mod_str:
                        full_detail += f" {mod_str} = {base_val}"
                    elif dice_count > 1:
                        full_detail += f" = {base_val}"

                    factor_descriptions.append(full_detail)
                    factor_values.append(dice_val)

                else:
                    try:
                        num = int(factor)
                        factor_values.append(num)
                        factor_descriptions.append(str(num))
                    except ValueError:
                        factor_values.append(0)
                        factor_descriptions.append(factor)

            term_val = 1
            for val in factor_values:
                term_val *= val

            if sign == "-":
                term_val = -term_val

            if len(factor_descriptions) > 1:
                term_desc = " * ".join(factor_descriptions)
                term_desc = f"({term_desc})"
            else:
                term_desc = (
                    factor_descriptions[0] if factor_descriptions else str(term_val)
                )

            if sign == "-":
                term_desc = f"-{term_desc}"
            elif sign == "+" and len(term_descriptions) > 0:
                term_desc = f"+{term_desc}"

            term_values.append(term_val)
            term_descriptions.append(term_desc)

        total = sum(term_values)

        if len(term_values) == 1:
            final_detail = term_descriptions[0].lstrip("+")
        else:
            final_detail = f"{' '.join(term_descriptions).lstrip('+')} = {total}"

        if final_detail and final_detail not in dice_detail:
            dice_detail.append(final_detail)

        return total, dice_detail, dice_sides

    @staticmethod
    def parse_dice_expr(expr: str) -> Tuple[int, List[str], Optional[int], bool]:
        """解析嵌套结构的骰子表达式，计算最终结果并记录每一步投掷详情

        运算顺序：
        1. 括号 ()
        2. 特殊运算符 max{}, min{}
        3. 骰子表达式 ndX 和修饰符 {m:k}, {l:k}
        4. 乘法 *
        5. 加减 +, -
        6. 比较 >, <, >=, <=, ==, !=

        Args:
            expr: str - 骰子表达式，支持格式如"d6"、"3d6"、"n3d6{m:5}"、"2*3d6"等

        Returns:
            Tuple[int, List[str], Optional[int], bool] -
                (总计算结果, 投掷详情列表, 骰子面数, 是否为比较结果)

        Notes:
            - 比较操作返回的结果是0或1（False或True）
            - 详细步骤列表会包含比较操作的描述
            - 该函数是骰子系统的核心解析函数
        """
        dice_detail = []
        detail: list[str] = []
        result: int | None = None

        def replace_parentheses(match: Match[str]) -> str:
            inner_expr = match.group(1)
            inner_total, inner_detail, inner_sides, _ = DiceEngine.parse_dice_expr(
                inner_expr
            )
            for detail in inner_detail:
                if detail not in dice_detail:
                    dice_detail.append(detail)
            return str(inner_total)

        expr = re.sub(r"\(([^()]+)\)", replace_parentheses, expr.strip())

        def find_balanced_braces(
            expr: str, start_idx: int
        ) -> Optional[Tuple[int, int]]:
            """查找匹配的平衡大括号"""
            if start_idx >= len(expr) or expr[start_idx] != "{":
                return None

            depth = 1
            for i in range(start_idx + 1, len(expr)):
                if expr[i] == "{":
                    depth += 1
                elif expr[i] == "}":
                    depth -= 1
                    if depth == 0:
                        return start_idx, i
            return None

        i = 0
        new_expr = expr
        while i < len(expr):
            if (
                expr[i : i + 3] in ["max", "min"]
                and i + 3 < len(expr)
                and expr[i + 3] == "{"
            ):
                op_type = expr[i : i + 3]
                brace_range = find_balanced_braces(expr, i + 3)
                if brace_range:
                    start, end = brace_range
                    inner_expr = expr[start + 1 : end]

                    inner_exprs = [
                        e.strip() for e in inner_expr.split(",") if e.strip()
                    ]
                    all_inner_values: list[int] = []
                    inner_detail_steps = []

                    for ie in inner_exprs:
                        dice_pattern = re.compile(r"(n)?(\d*)d(\d+)")
                        dice_match = dice_pattern.match(ie)

                        if dice_match:
                            has_no_dup = dice_match.group(1)
                            dice_count = dice_match.group(2)
                            dice_sides_val = int(dice_match.group(3))

                            if not dice_count:
                                dice_count = 1
                            else:
                                dice_count = int(dice_count)

                            if has_no_dup:
                                if dice_count > dice_sides_val:
                                    st.error(
                                        f"无重复骰点错误：数量{dice_count}不能超过面数{dice_sides_val}！"
                                    )
                                    return 0, [], None, False
                                rolls = random.sample(
                                    range(1, dice_sides_val + 1), dice_count
                                )
                            else:
                                rolls = [
                                    random.randint(1, dice_sides_val)
                                    for _ in range(dice_count)
                                ]

                            rolls_str = ",".join(map(str, rolls))
                            dice_detail.append(f"{ie} = [{rolls_str}]")
                            all_inner_values.extend(rolls)
                        else:
                            inner_total, inner_detail, inner_sides, _ = (
                                DiceEngine.parse_dice_expr(ie)
                            )
                            all_inner_values.append(inner_total)
                            inner_detail_steps.extend(inner_detail)

                    for step in inner_detail_steps:
                        if step not in dice_detail:
                            dice_detail.append(step)

                    rolls_str = ",".join(map(str, all_inner_values))
                    if op_type == "max":
                        result = max(all_inner_values)
                        detail = f"{op_type}{{{inner_expr}}} = {op_type}{{{rolls_str}}} = {result}"
                    elif op_type == "min":
                        result = min(all_inner_values)
                        detail = f"{op_type}{{{inner_expr}}} = {op_type}{{{rolls_str}}} = {result}"

                    if detail not in dice_detail:
                        dice_detail.append(detail)

                    new_expr = new_expr.replace(
                        f"{op_type}{{{inner_expr}}}", str(result), 1
                    )
                    i = end + 1
                    continue
            i += 1

        expr = new_expr

        comp_ops = [">=", "<=", "==", ">", "<", "!="]
        result = False
        for op in comp_ops:
            if op in expr:
                parts = expr.split(op)
                if len(parts) == 2:
                    left_expr = parts[0].strip()
                    right_expr = parts[1].strip()

                    left_total, left_detail, left_sides, _ = DiceEngine.parse_dice_expr(
                        left_expr
                    )
                    right_total, right_detail, right_sides, _ = (
                        DiceEngine.parse_dice_expr(right_expr)
                    )

                    str_detail = str(detail)

                    for str_detail in left_detail + right_detail:
                        if str_detail not in dice_detail:
                            dice_detail.append(str_detail)

                    if op == ">":
                        result = left_total > right_total
                    elif op == "<":
                        result = left_total < right_total
                    elif op == ">=":
                        result = left_total >= right_total
                    elif op == "<=":
                        result = left_total <= right_total
                    elif op == "==":
                        result = left_total == right_total
                    elif op == "!=":
                        result = left_total != right_total

                    compare_detail = f"{left_total} {op} {right_expr} = {result}"
                    if compare_detail not in dice_detail:
                        dice_detail.append(compare_detail)

                    return int(result), dice_detail, None, True

        total, detail, dice_sides = DiceEngine.parse_dice_detail(expr)

        for d in detail:
            if d not in dice_detail:
                dice_detail.append(d)

        return total, dice_detail, dice_sides, False


class WordExporter:
    """Word文档导出类，负责将内容导出为Word文档"""

    @staticmethod
    def insert_img_to_doc(doc, text: str, img_marks: Dict[str, str]) -> None:
        """将文本内容和图片插入到Word文档中，根据图片标记匹配并插入对应图片

        Args:
            doc: Document - python-docx的Document对象，代表要操作的Word文档
            text: str - 包含图片标记的编辑文本内容
            img_marks: dict - 图片标记与Base64编码图片数据的映射字典（key为标记，value为Base64字符串）

        Returns:
            None

        Notes:
            - 通过正则按图片标记分割文本，对标记插入对应图片（调整为300磅宽度）
            - 纯文本部分则添加为段落，保留原内容的文本和图片顺序
            - 图片宽度可通过导出页面的滑块调整
            - 该函数用于Word导出功能，将编辑内容转换为Word文档
        """
        parts: list[Any | str] = re.split(r"(\[IMG-\d+\])", text)
        for part in parts:
            if part in img_marks:
                img_data = base64.b64decode(img_marks[part])
                doc.add_picture(BytesIO(img_data), width=Pt(300))
            elif part.strip():
                doc.add_paragraph(part)


# 初始化配置
os.makedirs(DATA_DIR, exist_ok=True)
DataManager.init_data()

# 加载数据
settings = DataManager.load_data(SETTINGS_FILE)
edit_content = DataManager.load_data(CONTENT_FILE)
char_cards = DataManager.load_data(CHAR_CARDS_FILE)
dice_girls = DataManager.load_data(DICE_GIRLS_FILE)
works = DataManager.load_data(WORKS_FILE)

# 初始化会话状态
SessionManager.init_session_state()


def render_sidebar() -> str:
    """渲染侧边栏导航
    Args:
        None
    Returns:
        str - 选中的页面名称
    Notes:
        - 包含功能导航和字体设置
        - 功能导航使用radio组件实现页面切换
        - 字体设置会实时保存到文件
        - 该函数是整个应用的导航入口
    """
    with st.sidebar:
        st.header("功能导航")
        page = st.radio(
            "选择功能模块",
            ["创作区", "功能说明", "骰娘管理", "人物卡管理", "作品管理", "文档导出"],
            key="current_page",
        )
        st.divider()
        st.subheader("自定义提示符号")
        col1, col2 = st.columns(2)
        with col1:
            st.text_input(
                "成功",
                value=st.session_state.symbols["success"],
                key="symbols.success",
                on_change=SessionManager.update_symbol_settings,
            )
            st.text_input(
                "失败",
                value=st.session_state.symbols["failure"],
                key="symbols.failure",
                on_change=SessionManager.update_symbol_settings,
            )
        with col2:
            st.text_input(
                "普通",
                value=st.session_state.symbols["normal"],
                key="symbols.normal",
                on_change=SessionManager.update_symbol_settings,
            )
        return page


def render_dice_girl_info() -> None:
    """渲染右侧骰娘信息栏

    Args:
        None

    Returns:
        None

    Notes:
        - 显示当前骰娘的头像、名称和介绍
        - 提供骰娘切换功能
        - 显示骰娘的各类台词预览
        - 该组件在编辑区页面的右侧显示
    """
    st.subheader("当前骰娘")

    dice_girls = DataManager.load_data(DICE_GIRLS_FILE)
    dice_girl_options = {g_id: girl["name"] for g_id, girl in dice_girls.items()}
    selected_id = st.selectbox(
        "切换骰娘",
        options=list(dice_girl_options.keys()),
        format_func=lambda x: f"{dice_girl_options[x]}",
        index=list(dice_girl_options.keys()).index(st.session_state.selected_dice_girl)
        if st.session_state.selected_dice_girl in dice_girl_options
        else 0,
        key="right_dice_girl_selector",
    )

    if selected_id != st.session_state.selected_dice_girl:
        DiceGirlManager.save_selected_dice_girl(selected_id)

    current_girl = dice_girls.get(selected_id, dice_girls.get(DEFAULT_DICE_GIRL_ID, {}))
    avatar_html = DiceGirlManager.get_dice_girl_avatar_html(selected_id, size=64)

    st.markdown(
        f"""
        <div style="text-align: center; padding: 16px; background-color: #f0f2f6; border-radius: 8px;">
            {avatar_html or '<div style="width: 64px; height: 64px; background-color: #ddd; border-radius: 8px; margin: 0 auto;"></div>'}
            <h3 style="margin: 8px 0;">{current_girl.get("name", "默认骰娘")}</h3>
            <p style="color: #666; font-size: 14px;">{current_girl.get("intro", "基础骰娘，提供中立的骰子服务")}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("**台词预览：**")
    small_avatar = DiceGirlManager.get_dice_girl_avatar_html(selected_id, size=16)
    lines = current_girl.get("lines", {})
    for line_type, display_name in [
        ("success", "成功"),
        ("failure", "失败"),
        ("normal", "投掷"),
    ]:
        line_text = lines.get(line_type, "")
        if line_text:
            st.markdown(
                f"{small_avatar}**{display_name}：** {line_text}",
                unsafe_allow_html=True,
            )


def render_dice_roll_result(
    total: int, dice_detail: List[str], is_comparison: bool
) -> None:
    """渲染骰子投掷结果
    Args:
        total: int - 计算结果
        dice_detail: List[str] - 投掷详情
        is_comparison: bool - 是否为比较结果
    Returns:
        None
    """
    symbols = st.session_state.symbols
    line = DiceGirlManager.get_dice_girl_line("normal")
    result_text = f"{total}"

    if is_comparison:
        result_desc = symbols["success"] if total else symbols["failure"]
        result_text = f"{result_desc} {total}"

    detail_text = ", ".join(dice_detail)
    embed_text = f"{line}{detail_text}结果：{total}"

    current_work_id = st.session_state.current_work_id
    works = DataManager.load_data(WORKS_FILE)
    if current_work_id in works:
        works[current_work_id]["content"]["text"] += embed_text
        DataManager.save_data(WORKS_FILE, works)

    st.success(f"{line}")
    st.info(f"骰子投掷详情：{detail_text}")
    st.markdown(f"**结果：** {result_text}")


def render_multi_expr_result(
    all_results: List[int],
    all_details: List[str],
    all_is_comparison: List[bool],
    expr_list: List[str],
) -> None:
    """渲染多个表达式的骰子投掷结果
    Args:
        all_results: List[int] - 所有表达式的结果列表
        all_details: List[str] - 所有投掷详情列表
        all_is_comparison: List[bool] - 是否为比较结果的列表
        expr_list: List[str] - 原始表达式列表
    Returns:
        None
    """
    symbols = st.session_state.symbols
    line = DiceGirlManager.get_dice_girl_line("normal")

    result_texts = []
    for i, (result, is_comp) in enumerate(zip(all_results, all_is_comparison)):
        if is_comp:
            result_desc = symbols["success"] if result else symbols["failure"]
            result_texts.append(f"{expr_list[i]}: {result_desc} {result}")
        else:
            result_texts.append(f"{expr_list[i]}: {result}")

    detail_text = ", ".join(all_details)
    embed_text = f"{line}{detail_text}结果：{' | '.join(map(str, all_results))}"

    current_work_id = st.session_state.current_work_id
    works = DataManager.load_data(WORKS_FILE)
    if current_work_id in works:
        works[current_work_id]["content"]["text"] += embed_text
        DataManager.save_data(WORKS_FILE, works)

    st.success(f"{line}")
    st.info(f"骰子投掷详情：{detail_text}")
    st.markdown(f"**结果：** {' | '.join(result_texts)}")


def render_work_selector() -> None:
    """渲染作品选择器

    Args:
        None

    Returns:
        None

    Notes:
        - 显示所有作品列表
        - 提供创建新作品和删除作品的功能
        - 显示当前选中的作品
    """
    st.subheader("作品管理")

    works = DataManager.load_data(WORKS_FILE)
    work_options = {w_id: work["name"] for w_id, work in works.items()}
    current_work_id = st.session_state.current_work_id
    if current_work_id not in work_options:
        current_work_id = DEFAULT_WORK_ID
        st.session_state.current_work_id = current_work_id

    selected_work_id = st.selectbox(
        "选择作品",
        options=list(work_options.keys()),
        format_func=lambda x: f"{work_options[x]}",
        index=list(work_options.keys()).index(current_work_id),
        key="work_selector",
    )

    if selected_work_id != st.session_state.current_work_id:
        WorkManager.switch_work(selected_work_id)

    with st.expander("创建新作品"):
        new_work_name = st.text_input("作品名称", placeholder="输入作品名称")
        new_work_id = st.text_input("作品ID（唯一标识）", placeholder="输入唯一ID")

        if (
            st.button("创建作品")
            and new_work_name
            and new_work_id
            and new_work_id not in works
        ):
            works[new_work_id] = {
                "name": new_work_name,
                "content": {"text": "", "img_marks": {}},
            }
            DataManager.save_data(WORKS_FILE, works)
            WorkManager.switch_work(new_work_id)
            st.success(f"已创建作品：{new_work_name}")
            st.rerun()
        elif new_work_id in works:
            st.error("作品ID已存在，请使用不同的ID")

    if st.session_state.current_work_id != DEFAULT_WORK_ID:
        if st.button("🗑️ 删除当前作品", type="secondary"):
            WorkManager.delete_work(st.session_state.current_work_id)


def render_creation_page() -> None:
    """渲染创作区页面

    Args:
        None

    Returns:
        None

    Notes:
        - 包含骰子运算、文本编辑和图片管理三大功能区域
        - 右侧显示骰娘信息
        - 支持历史记录调用和清除
        - 该页面是应用的核心功能页面
    """
    col_main, col_dice_girl = st.columns([3, 1])

    with col_main:
        render_work_selector()

        st.divider()
        st.subheader("骰子运算")

        dice_expr = st.text_input(
            "骰子表达式（支持简写：d6/n3d6{m:5}/2*3d6等）",
            placeholder="示例：d6、3d6{m:5}、n2d10*2",
            key="dice_expr",
        )

        st.caption(
            "支持特殊运算符：max{3d6}（奖励骰，取最大值）、min{3d6}（惩罚骰，取最小值）"
        )
        st.caption(
            "支持比较操作：d20>10（结果大于10则为True）、d6==4（结果等于4则为True）"
        )
        st.caption("支持多表达式：用逗号分隔多个表达式，如d6,d20>10,max{3d6}")

        if st.button("投掷骰子"):
            if not dice_expr.strip():
                st.warning("请输入有效的骰子表达式！")
                return

            try:
                expr_list = [
                    expr.strip() for expr in dice_expr.split(",") if expr.strip()
                ]
                if not expr_list:
                    st.warning("请输入有效的骰子表达式！")
                    return

                all_results = []
                all_details = []
                all_is_comparison = []

                for expr in expr_list:
                    total, dice_detail, dice_sides, is_comparison = (
                        DiceEngine.parse_dice_expr(expr)
                    )
                    all_results.append(total)
                    all_details.extend(dice_detail)
                    all_is_comparison.append(is_comparison)

                if len(expr_list) > 1:
                    render_multi_expr_result(
                        all_results, all_details, all_is_comparison, expr_list
                    )
                else:
                    render_dice_roll_result(
                        all_results[0], all_details, all_is_comparison[0]
                    )

            except Exception as e:
                error_line = DiceGirlManager.get_dice_girl_line("failure")
                st.error(
                    f"{error_line}表达式解析错误：{str(e)}（示例格式：d6、3d6{{m:5}}）"
                )

        st.divider()
        st.subheader("内容编辑")

        works = DataManager.load_data(WORKS_FILE)
        current_work_id = st.session_state.current_work_id
        if current_work_id not in works:
            current_work_id = DEFAULT_WORK_ID
            st.session_state.current_work_id = current_work_id

        content_text = works[current_work_id]["content"]["text"]
        new_content = st.text_area(
            "编辑内容（可手动移动[IMG-数字]标记调整图片位置）",
            value=content_text,
            height=300,
        )

        if new_content != content_text:
            works[current_work_id]["content"]["text"] = new_content
            DataManager.save_data(WORKS_FILE, works)

        st.divider()
        st.subheader("图片管理")
        st.file_uploader("上传图片", type=["png", "jpg", "jpeg"], key="img_uploader")
        st.button("插入图片标记", on_click=WorkManager.add_img_mark)

        img_marks = works[current_work_id]["content"]["img_marks"]
        if img_marks:
            st.subheader("已插入图片预览")
            cols = st.columns(2)
            for idx, (mark, img_base64) in enumerate(img_marks.items()):
                with cols[idx % 2]:
                    img_data = base64.b64decode(img_base64)
                    img = Image.open(BytesIO(img_data))
                    st.image(img, caption=mark, use_column_width=True)
                    if st.button(f"删除{mark}", key=f"del_img_{mark}"):
                        del works[current_work_id]["content"]["img_marks"][mark]
                        works[current_work_id]["content"]["text"] = works[
                            current_work_id
                        ]["content"]["text"].replace(mark, "")
                        DataManager.save_data(WORKS_FILE, works)
                        st.rerun()

        st.button(
            "保存所有内容", on_click=lambda: DataManager.save_data(WORKS_FILE, works)
        )

    with col_dice_girl:
        render_dice_girl_info()


def render_dice_girl_management() -> None:
    """渲染骰娘管理页面

    Args:
        None

    Returns:
        None

    Notes:
        - 支持新建、编辑和删除骰娘
        - 可上传骰娘头像
        - 可设置台词
        - 显示已创建的骰娘列表
        - 该页面用于管理骰娘数据
    """
    st.subheader("骰娘管理系统")

    st.markdown("### 新建/编辑骰娘")
    dice_girls = DataManager.load_data(DICE_GIRLS_FILE)
    girl_ids = list(dice_girls.keys())
    selected_edit_id = st.selectbox(
        "选择要编辑的骰娘（选新建则创建新骰娘）",
        options=["新建"] + girl_ids,
        key="edit_girl_selector",
    )

    is_new = selected_edit_id == "新建"
    girl_id = (
        st.text_input(
            "骰娘ID（唯一标识，字母数字）",
            placeholder="例如：lucky_girl",
            disabled=not is_new,
        )
        if is_new
        else selected_edit_id
    )

    default_data = (
        dice_girls.get(
            girl_id,
            {
                "name": "",
                "intro": "",
                "avatar": "",
                "lines": {
                    "normal": "",
                },
            },
        )
        if not is_new
        else {
            "name": "",
            "intro": "",
            "avatar": "",
            "lines": {
                "normal": "",
            },
        }
    )

    with st.form(f"dice_girl_form_{girl_id}"):
        st.markdown("#### 基本信息")
        name = st.text_input("骰娘名称（支持中文）", value=default_data["name"])
        intro = st.text_area("骰娘介绍", value=default_data["intro"], height=100)

        st.markdown("#### 头像设置")
        avatar_file = st.file_uploader(
            "上传头像（PNG/JPG格式）",
            type=["png", "jpg", "jpeg"],
            key=f"avatar_{girl_id}",
        )
        if default_data.get("avatar"):
            st.markdown("**当前头像预览：**")
            st.image(
                BytesIO(base64.b64decode(default_data["avatar"])),
                width=100,
                caption="当前头像",
            )

        st.markdown("#### 台词设置")
        st.caption("留空则使用默认文本")
        lines = {}
        for line_type, display_name in [
            ("normal", "投掷台词"),
        ]:
            lines[line_type] = st.text_input(
                display_name, value=default_data["lines"].get(line_type, "")
            )

        col_save, col_delete = st.columns(2)
        with col_save:
            save_btn = st.form_submit_button("保存骰娘")
        with col_delete:
            delete_btn = (
                st.form_submit_button("删除骰娘", type="secondary")
                if not is_new and girl_id != DEFAULT_DICE_GIRL_ID
                else None
            )

        if save_btn and (not is_new or (is_new and girl_id and girl_id.strip())):
            avatar_base64 = default_data.get("avatar", "")
            if avatar_file:
                avatar_bytes = avatar_file.read()
                avatar_base64 = base64.b64encode(avatar_bytes).decode("utf-8")

            dice_girls[girl_id] = {
                "name": name,
                "intro": intro,
                "avatar": avatar_base64,
                "lines": lines,
            }
            DataManager.save_data(DICE_GIRLS_FILE, dice_girls)
            st.success(f"已保存骰娘：{name}")
            st.rerun()

        if delete_btn and girl_id != DEFAULT_DICE_GIRL_ID:
            DiceGirlManager.delete_dice_girl(girl_id)

    st.divider()

    st.markdown("### 骰娘库")
    if dice_girls:
        for g_id, girl in dice_girls.items():
            with st.expander(girl["name"], expanded=False):
                st.markdown(f"**ID：** {g_id}")
                st.markdown(f"**介绍：** {girl['description']}")

                if girl.get("avatar"):
                    st.markdown("**头像：**")
                    st.image(
                        BytesIO(base64.b64decode(girl["avatar"])),
                        width=80,
                        caption=f"{girl['name']}的头像",
                    )

                st.markdown("**台词预览：**")
                for line_type, display_name in [
                    ("normal", "投掷"),
                ]:
                    st.write(
                        f"- {display_name}：{girl['lines'].get(line_type, '未设置')}"
                    )
    else:
        st.info("暂无创建的骰娘")


def render_function_guide() -> None:
    """渲染功能说明页面
    Args:
        None
    Returns:
        None
    Notes:
        - 详细说明工具的各项功能
        - 包括基本使用方法、高级功能等
        - 提供示例说明
        - 该页面用于帮助用户了解工具的使用方法
    """
    st.subheader("安科创作工具使用指南")
    st.markdown("""# 安科创作工具功能详解
安科创作工具是一款专为网络安科写作设计的辅助工具，集成了骰子系统、纯文本编辑、人物卡管理等功能，帮助作者更高效地进行安科创作。

## 核心功能

### 1. 骰子系统
- **基础骰子**：支持d6、3d6等基本骰子表达式
- **修正值**：支持d20+5、3d6-2等修正值操作
- **保底/封顶**：支持d20{m:5}{l:15}等保底封顶机制
- **特殊运算符**：
  - `max{3d6}`：奖励骰，取最大值
  - `min{3d6}`：惩罚骰，取最小值
- **比较操作**：支持d20>10等比较操作

### 2. 纯文本编辑
- **内容编辑**：提供简洁的文本编辑区域
- **图片插入**：支持上传并插入图片
- **多作品管理**：支持创建和管理多个作品

### 3. 骰娘系统
- **自定义骰娘**：可以创建多个骰娘角色
- **台词设置**：为成功、失败、投掷三种场景设置专属台词
- **头像上传**：为骰娘添加个性化头像

### 4. 人物卡管理
- **创建人物卡**：记录角色设定
- **插入人物卡**：快速将人物卡信息插入到创作中
- **ID识别**：支持重名但ID唯一的人物卡

### 5. 作品管理
- **多作品支持**：可以创建多个独立作品
- **内容隔离**：不同作品的内容互不干扰
- **导出功能**：支持导出为Word文档

## 使用指南

### 骰子系统使用
1. 在创作区的骰子运算区域输入骰子表达式
2. 点击"投掷骰子"按钮进行运算
3. 结果会自动插入到编辑区域

示例：
- `d20`：单个20面骰
- `3d6`：3个6面骰
- `max{3d6}`：3个6面骰取最大值（奖励骰）
- `d20>10`：检定DC10是否通过

### 纯文本编辑
1. 在编辑区域直接输入和编辑内容
2. 使用图片管理功能插入图片
3. 所有内容会自动保存

### 作品管理
1. 在作品管理区域创建新作品
2. 为作品设置名称和唯一ID
3. 切换不同作品进行独立创作
4. 每个作品有独立的内容

### 骰娘管理
1. 在骰娘管理页面创建新骰娘
2. 设置骰娘名称、介绍和台词（成功、失败、投掷）
3. 上传骰娘头像
4. 在创作区切换使用不同骰娘

### 人物卡管理
1. 在人物卡管理页面创建新人物卡
2. 设置人物卡ID、名称和描述
3. 上传人物图片
4. 在创作区插入人物卡信息

## 导出功能
1. 在文档导出页面设置导出选项
2. 点击"导出为Word文档"按钮
3. 下载生成的Word文档
4. 导出的文档保留所有格式和图片

## 高级技巧
- **自定义提示符号**：在侧边栏自定义成功、失败等提示符号
- **多作品切换**：同时进行多个安科项目的创作

安科创作工具旨在提供流畅、高效的安科写作体验，希望这款工具能帮助您更好地进行创作！""")


def render_character_cards() -> None:
    """渲染人物卡管理页面

    Args:
        None

    Returns:
        None

    Notes:
        - 支持新建、编辑和删除人物卡
        - 可上传人物图片
        - 可查看和插入已保存的人物卡
        - 该页面用于管理角色设定数据
    """
    st.subheader("人物卡管理系统")

    st.markdown("### 新建/编辑人物卡")
    char_cards = DataManager.load_data(CHAR_CARDS_FILE)
    card_ids = list(char_cards.keys())
    selected_edit_id = st.selectbox(
        "选择要编辑的人物卡（选新建则创建新人物卡）",
        options=["新建"] + card_ids,
        key="edit_card_selector",
    )

    is_new = selected_edit_id == "新建"
    card_id = (
        st.text_input(
            "人物卡ID（唯一标识）",
            placeholder="例如：character_001",
            disabled=not is_new,
        )
        if is_new
        else selected_edit_id
    )

    default_data = (
        char_cards.get(
            card_id,
            {
                "name": "",
                "desc": "",
                "img": "",
            },
        )
        if not is_new
        else {
            "name": "",
            "desc": "",
            "img": "",
        }
    )

    with st.form(f"character_card_form_{card_id}"):
        st.markdown("#### 基本信息")
        name = st.text_input("人物卡名称", value=default_data["name"])
        desc = st.text_area("人物描述", value=default_data["desc"], height=200)

        st.markdown("#### 人物图片")
        card_img = st.file_uploader(
            "上传人物图片",
            type=["png", "jpg", "jpeg"],
            key=f"card_img_{card_id}",
        )
        if default_data.get("img"):
            st.markdown("**当前图片预览：**")
            st.image(
                BytesIO(base64.b64decode(default_data["img"])),
                width=150,
                caption="当前人物图片",
            )

        col_save, col_delete = st.columns(2)
        with col_save:
            save_btn = st.form_submit_button("保存人物卡")
        with col_delete:
            delete_btn = (
                st.form_submit_button("删除人物卡", type="secondary")
                if not is_new
                else None
            )

        if save_btn and (not is_new or (is_new and card_id and card_id.strip())):
            img_base64 = default_data.get("img", "")
            if card_img:
                img_bytes = card_img.read()
                img_base64 = base64.b64encode(img_bytes).decode("utf-8")

            char_cards[card_id] = {
                "name": name,
                "desc": desc,
                "img": img_base64,
            }
            DataManager.save_data(CHAR_CARDS_FILE, char_cards)
            st.success(f"已保存人物卡：{name}")
            st.rerun()

        if delete_btn:
            CharacterCardManager.delete_character_card(card_id)

    st.divider()

    st.markdown("### 人物卡库")
    if char_cards:
        for c_id, card in char_cards.items():
            with st.expander(f"📇 {card['name']} (ID: {c_id})", expanded=False):
                col1, col2 = st.columns([1, 2])
                with col1:
                    if card.get("img"):
                        img_data = base64.b64decode(card["img"])
                        img = Image.open(BytesIO(img_data))
                        st.image(img, use_column_width=True)
                    else:
                        st.image(
                            "https://via.placeholder.com/150?text=无图片",
                            use_column_width=True,
                        )
                with col2:
                    st.markdown(f"**ID：** {c_id}")
                    st.markdown(f"**描述：** {card.get('desc', '无描述信息')}")
                    st.markdown("---")
                    col_btn1, col_btn2 = st.columns(2)
                    with col_btn1:
                        if st.button("插入到创作区", key=f"insert_{c_id}"):
                            insert_line = DiceGirlManager.get_dice_girl_line("normal")
                            works = DataManager.load_data(WORKS_FILE)
                            current_work_id = st.session_state.current_work_id
                            if current_work_id in works:
                                works[current_work_id]["content"]["text"] += (
                                    f"{insert_line}【人物卡：{card['name']}】{card['desc']}"
                                )
                                if card["img"]:
                                    mark_id = (
                                        len(
                                            works[current_work_id]["content"][
                                                "img_marks"
                                            ]
                                        )
                                        + 1
                                    )
                                    img_mark = f"[IMG-{mark_id}]"
                                    works[current_work_id]["content"]["img_marks"][
                                        img_mark
                                    ] = card["img"]
                                    works[current_work_id]["content"]["text"] += (
                                        f"{img_mark}"
                                    )
                                DataManager.save_data(WORKS_FILE, works)
                                st.success(f"已将「{card['name']}」插入到创作区！")
                    with col_btn2:
                        st.button(
                            "删除人物卡",
                            key=f"delete_{c_id}",
                            on_click=CharacterCardManager.delete_character_card,
                            args=(c_id,),
                            type="secondary",
                        )
    else:
        st.info("暂无保存的人物卡，点击上方表单创建新人物卡吧！")


def render_work_management() -> None:
    """渲染作品管理页面

    Args:
        None

    Returns:
        None

    Notes:
        - 支持创建、编辑和删除作品
        - 显示所有作品列表
        - 可以查看作品基本信息
        - 该页面用于管理不同作品
    """
    st.subheader("作品管理系统")

    st.markdown("### 作品列表")
    works = DataManager.load_data(WORKS_FILE)
    if works:
        for w_id, work in works.items():
            with st.expander(f"📚 {work['name']} (ID: {w_id})", expanded=False):
                st.markdown(f"**ID：** {w_id}")
                st.markdown(f"**内容长度：** {len(work['content']['text'])} 字符")

                st.markdown("---")
                col_btn1, col_btn2 = st.columns(2)
                with col_btn1:
                    if st.button("切换到此作品", key=f"switch_{w_id}"):
                        WorkManager.switch_work(w_id)
                        st.success(f"已切换到作品：{work['name']}")
                        st.rerun()
                with col_btn2:
                    if w_id != DEFAULT_WORK_ID and st.button(
                        "删除作品", key=f"delete_work_{w_id}", type="secondary"
                    ):
                        WorkManager.delete_work(w_id)
    else:
        st.info("暂无创建的作品，点击下方表单创建新作品吧！")

    st.divider()

    st.markdown("### 创建新作品")
    with st.form("new_work_form"):
        work_name = st.text_input("作品名称", placeholder="输入作品名称")
        work_id = st.text_input("作品ID（唯一标识）", placeholder="输入唯一ID")

        submit_btn = st.form_submit_button("创建作品")
        if submit_btn and work_name and work_id:
            if work_id in works:
                st.error("作品ID已存在，请使用不同的ID")
            else:
                works[work_id] = {
                    "name": work_name,
                    "content": {"text": "", "img_marks": {}},
                }
                DataManager.save_data(WORKS_FILE, works)
                st.success(f"已创建作品：{work_name}")
                st.rerun()


def render_word_export() -> None:
    """渲染文档导出页面
    Args:
        None
    Returns:
        None
    Notes:
        - 设置导出文档的名称和图片宽度
        - 生成Word文档并提供下载链接
        - 保留编辑内容中的文本和图片
        - 该页面用于将内容导出为Word文档
    """
    st.subheader("文档导出")
    works = DataManager.load_data(WORKS_FILE)
    work_options = {w_id: work["name"] for w_id, work in works.items()}
    selected_work_id = st.selectbox(
        "选择要导出的作品",
        options=list(work_options.keys()),
        format_func=lambda x: f"{work_options[x]}",
        index=list(work_options.keys()).index(st.session_state.current_work_id)
        if st.session_state.current_work_id in work_options
        else 0,
        key="export_work_selector",
    )
    export_name = st.text_input(
        "文档名称",
        value=f"{works[selected_work_id]['name']}文档",
        placeholder="输入导出的文档名称",
    )
    export_img_width = st.slider(
        "图片宽度（磅）",
        min_value=100,
        max_value=500,
        value=300,
        step=20,
    )
    st.divider()
    if st.button("导出为Word文档", type="primary"):
        doc = Document()
        font_name = "宋体"
        font_size = Pt(12)
        content_text = works[selected_work_id]["content"]["text"]
        img_marks = works[selected_work_id]["content"]["img_marks"]
        parts = re.split(r"(\[IMG-\d+\])", content_text)
        for part in parts:
            if part in img_marks:
                img_data = base64.b64decode(img_marks[part])
                doc.add_picture(BytesIO(img_data), width=Pt(export_img_width))
            elif part.strip():
                para = doc.add_paragraph(part)
                for run in para.runs:
                    run.font.name = font_name
                    run.font.size = font_size
        safe_name = re.sub(r'[\/*?:"<>|]', "", export_name)
        doc_path = os.path.join(DATA_DIR, f"{safe_name}.docx")
        try:
            doc.save(doc_path)
            st.success(f"✅ Word文档已导出：{doc_path}")
            with open(doc_path, "rb") as f:
                st.download_button(
                    label="📥 下载文档",
                    data=f,
                    file_name=f"{safe_name}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        except Exception as e:
            st.error(f"导出失败: {str(e)}")


def main() -> None:
    """主应用入口

    Args:
        None

    Returns:
        None

    Notes:
        - 初始化应用界面
        - 渲染侧边栏导航
        - 根据选择的页面渲染相应内容
        - 处理全局异常
        - 该函数是整个应用的入口点
    """
    st.set_page_config(
        page_title="安科创作工具",
        page_icon="🎲",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    st.title("🎲 安科创作工具")

    page = render_sidebar()

    page_handlers: Dict[str, Callable[[], None]] = {
        "创作区": render_creation_page,
        "骰娘管理": render_dice_girl_management,
        "功能说明": render_function_guide,
        "人物卡管理": render_character_cards,
        "作品管理": render_work_management,
        "文档导出": render_word_export,
    }

    if page in page_handlers:
        page_handlers[page]()
    else:
        st.error("未知页面")
    st.divider()
    st.markdown(
        """
    <div style="text-align: center; padding: 20px 0; color: #666; font-size: 14px; line-height: 1.8;">
        <p>© 2025 ORIEGO2187 版权所有</p>
        <p style="margin-top: 8px;">
            <i class="fa-solid fa-code-branch" style="margin-right: 6px; color: #4299e1;"></i>
            基于MIT协议开源 · 自由使用/修改/分发 · 禁止商业用途 · 保留版权声明
        </p>
        <p style="margin-top: 4px; font-size: 12px; color: #999;">
            MIT License | Open Source & Free to Use
        </p>
    </div>
    """,
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
