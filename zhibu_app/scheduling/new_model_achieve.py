import pandas as pd
import datetime
from datetime import timedelta
from typing import List, Dict, Union, Any, Tuple
import pyscipopt as scip
from typing import List, Dict, Tuple
from dataclasses import dataclass
from collections import defaultdict
from copy import deepcopy
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import copy
import numpy as np
import os
import logging
import time
import ast
from typing import List, Dict, Any, Tuple, Callable
import datetime
from datetime import datetime as dt, timedelta
import logging
from collections import defaultdict
import copy
from datetime import date
from dataclasses import dataclass, field
from typing import List, Dict, Union
# ----------------------------------------------------------------------
# 日志配置
# ----------------------------------------------------------------------
log_formatter = logging.Formatter(
    fmt='%(asctime)s %(levelname)s %(name)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
file_handler = logging.FileHandler('scheduling.log', mode='w', encoding='utf-8')
file_handler.setFormatter(log_formatter)
stream_handler = logging.StreamHandler()
stream_handler.setFormatter(log_formatter)

logging.basicConfig(level=logging.INFO, handlers=[file_handler, stream_handler])
logger = logging.getLogger(__name__)

# --- 1. 数据结构定义 (与上一版一致) ---
@dataclass
class Machine:
    """机器的数据结构 (ID为字符串)"""
    id: str
    type: str
    startup_cost: float
    color_priority: Dict[str, Union[int, float]]
    startup_time: float  # 可用时间的秒级时间戳 (相对于调度起点)
    fluorescence: bool  # 荧光属性
    is_down: int  # 新增：停台属性 0=不停台，1=停台
    auxiliary_machine: str  # 新增：辅助机台ID，None/空则为""

    def __repr__(self) -> str:
        return ((f"Machine(id='{self.id}', type='{self.type}', startup_cost={self.startup_cost}, "
                 f"color_priority={self.color_priority}, startup_time={self.startup_time:.0f}, "
                 f"fluorescence={self.fluorescence}, is_down={self.is_down},"
                 f"auxiliary_machine='{self.auxiliary_machine}')"))


@dataclass
class Order:
    """订单的数据结构 (时间单位已更新)"""
    id: str
    due_time: float  # 交期 (单位: 秒, 相对于调度起点)
    machine_type: str
    color: List[str]  # 支持颜色列表
    priority: float
    production_time: float  # 生产时长 (单位: 秒)
    order_type: str
    machine_assign: str
    fluorescence: bool  # 是否荧光属性
    same_number_order: List[str] = field(default_factory=list)  # 新增：同物料订单ID列表

    def __repr__(self) -> str:
        return (f"Order(id='{self.id}', due_time={self.due_time:.0f}, machine_type='{self.machine_type}', "
                f"color={self.color}, priority={self.priority}, production_time={self.production_time}, "
                f"order_type='{self.order_type}', machine_assign='{self.machine_assign}', "
                f"fluorescence={self.fluorescence}, same_number_order={self.same_number_order})")


@dataclass
class CalendarDay:
    date: date
    is_working: bool

    def __repr__(self) -> str:
        return f"CalendarDay(date={self.date.isoformat()}, is_working='{self.is_working}"

SCHEDULING_START_DATE = datetime.date(2025, 9, 10)
SCHEDULING_START_TIMESTAMP = datetime.datetime.combine(SCHEDULING_START_DATE, datetime.time.min).timestamp()
ALL_COLORS = {'全白', '浅色', '中色', '深色'}
# 机器无法生产某颜色时，若生产改颜色产生的惩罚
HIGH_COST = 1e7

def process_input_data(file_path: str) -> Tuple[List[Machine], List[Order]]:
    """
    从Excel文件读取并处理机器和订单数据
    :param file_path: Excel文件路径
    :return: 机器列表, 订单列表
    """
    try:
        # 读取各个工作表
        machine_df = pd.read_excel(file_path, sheet_name='Machine', dtype={'id': str})
        order_df = pd.read_excel(file_path, sheet_name='Order')
        holidays_df = pd.read_excel(file_path, sheet_name='Holidays', header=None)
        logger.info(f"成功读取Excel文件：{file_path}")
    except Exception as e:
        logger.error(f"读取Excel文件失败：{str(e)}", exc_info=True)
        return [], []

    # 解析假期数据（格式："开始日期 至 结束日期"）
    holidays = []
    for _, row in holidays_df[1:].iterrows():  # 跳过表头
        try:
            if pd.isna(row[0]):
                continue
            parts = str(row[0]).split(' 至 ')
            if len(parts) != 2:
                raise ValueError("格式错误，需包含' 至 '分隔符")
            start_time = pd.to_datetime(parts[0]).timestamp()
            end_time = pd.to_datetime(parts[1]).timestamp()
            holidays.append((start_time, end_time))
        except Exception as e:
            logger.warning(f"解析假期数据失败（行值：{row[0]}）：{str(e)}")
            continue
    logger.info(f"解析到 {len(holidays)} 个假期时段")

    # ---------------------- 处理机器数据 ----------------------
    machines = []
    # 新增auxiliary_machine到必要列列表
    required_machine_cols = ['id', 'type', 'startup_cost', 'color_priority', 'startup_time', 'fluorescence',
                             'downstate', 'auxiliary_machine']
    missing_cols = [col for col in required_machine_cols if col not in machine_df.columns]
    if missing_cols:
        logger.error(f"Machine表缺少必要列：{missing_cols}")
        return [], []

    for idx, row in machine_df.iterrows():
        try:
            # --- MODIFIED: 关键修改点 1 - 统一机器ID格式 ---
            # 确保ID被当作字符串处理，并保留前导零
            raw_id = row['id']
            if pd.isna(raw_id):
                logger.warning(f"跳过空机器ID（行号：{idx + 2}）")
                continue

            # 统一处理：先转成字符串，去除可能的小数点，再格式化为4位，不足补0
            machine_id = str(raw_id).split('.')[0]  # 去除 .0
            if machine_id.isdigit() and len(machine_id) < 4:
                machine_id = machine_id.zfill(4)  # 不足4位，左侧补0
            else:
                machine_id = machine_id.strip()

            # 1. 解析颜色优先级
            parsed_color_priority = {}
            raw_priority_str = str(row.get('color_priority', '{}')).strip()
            if raw_priority_str and raw_priority_str != '{}':
                color_pairs = [pair.strip() for pair in raw_priority_str.split(',') if pair.strip()]
                for pair in color_pairs:
                    if ':' not in pair:
                        continue
                    color, cost = pair.split(':', 1)
                    color = color.strip()
                    try:
                        parsed_color_priority[color] = int(float(cost.strip()))
                    except:
                        logger.warning(f"机器 {machine_id} 颜色优先级解析失败（{pair}）")

            # 补充缺失颜色的高惩罚成本
            for color in ALL_COLORS:
                if color not in parsed_color_priority:
                    parsed_color_priority[color] = HIGH_COST

            if not parsed_color_priority:
                logger.warning(f"机器 {machine_id} 无有效颜色优先级，跳过")
                continue

            # 2. 解析启动时间（转换为相对秒数）
            startup_time_in_seconds = 0
            try:
                startup_datetime = pd.to_datetime(row['startup_time'])
                machine_start_timestamp = startup_datetime.timestamp()

                # 处理假期影响：若启动时间在假期内，调整为假期结束时间
                for holiday_start, holiday_end in holidays:
                    if holiday_start <= machine_start_timestamp <= holiday_end:
                        machine_start_timestamp = holiday_end
                        logger.info(f"机器 {machine_id} 启动时间在假期内，调整为假期结束时间")
                        break

                # 计算相对调度起点的秒数（减去时区误差8小时）
                relative_startup_seconds = machine_start_timestamp - SCHEDULING_START_TIMESTAMP - 28800
                startup_time_in_seconds = max(0, relative_startup_seconds)
            except Exception as e:
                logger.warning(f"机器 {machine_id} 启动时间解析失败，默认设为0：{str(e)}")
                startup_time_in_seconds = 0

            # 3. 解析荧光属性
            fluorescence = False
            fluorescence_val = row['fluorescence']
            try:
                if isinstance(fluorescence_val, str):
                    fluorescence_str = fluorescence_val.strip().lower()
                    fluorescence = fluorescence_str in ['是', 'true', '1', 'yes']
                elif isinstance(fluorescence_val, (int, float)):
                    fluorescence = bool(fluorescence_val)
                else:
                    fluorescence = bool(fluorescence_val)
            except Exception as e:
                logger.warning(f"机器 {machine_id} 荧光属性解析失败，默认设为False：{str(e)}")

            # 4. 解析停台属性（对应downstate列）
            is_down = 0  # 默认不停台
            downstate_val = row['downstate']
            try:
                if isinstance(downstate_val, str):
                    downstate_str = downstate_val.strip().lower()
                    if downstate_str in ['1', '是', 'true', 'down']:
                        is_down = 1
                    elif downstate_str in ['0', '否', 'false', 'up']:
                        is_down = 0
                    else:
                        logger.warning(f"机器 {machine_id} downstate值不合法（{downstate_val}），默认设为0")
                elif isinstance(downstate_val, (int, float)):
                    is_down = 1 if downstate_val >= 1 else 0
                else:
                    logger.warning(f"机器 {machine_id} downstate类型不支持，默认设为0")
            except Exception as e:
                logger.warning(f"机器 {machine_id} downstate解析失败，默认设为0：{str(e)}")

            # 5. 新增：解析辅助机台字段
            # --- MODIFIED: 关键修改点 2 - 统一辅助机台ID格式 ---
            auxiliary_machine = ""
            aux_machine_val = row['auxiliary_machine']
            try:
                if pd.notna(aux_machine_val):
                    raw_aux_str = str(aux_machine_val).split('.')[0]  # 去除 .0

                    if raw_aux_str.lower() in ['none', '空', '无', '']:
                        auxiliary_machine = ""
                    elif raw_aux_str.isdigit() and len(raw_aux_str) < 4:
                        auxiliary_machine = raw_aux_str.zfill(4)  # 不足4位，左侧补0
                    else:
                        auxiliary_machine = raw_aux_str.strip()
            except Exception as e:
                logger.warning(f"机器 {machine_id} 辅助机台解析失败，默认设为空：{str(e)}")

            # 创建机器对象（新增auxiliary_machine参数）
            machine = Machine(
                id=machine_id,
                type=str(row['type']).strip(),
                startup_cost=float(row['startup_cost']) if not pd.isna(row['startup_cost']) else 0.0,
                color_priority=parsed_color_priority,
                startup_time=startup_time_in_seconds,
                fluorescence=fluorescence,
                is_down=is_down,
                auxiliary_machine=auxiliary_machine  # 新增字段赋值
            )
            machines.append(machine)
        except Exception as e:
            logger.error(f"处理机器数据失败（行号：{idx + 2}）：{str(e)}", exc_info=True)
            continue
    # --- NEW: 开始新增的后处理步骤 ---
    # 在所有机器对象创建完毕后，检查并清理无效的辅助机台关系
    logger.info("开始后处理：检查并清理因停台导致的无效辅助机台关系...")

    # 1. 为了快速查找，先创建一个机器ID到机器对象的映射
    machine_map = {m.id: m for m in machines}

    # 2. 遍历所有机器，检查它们的辅助机台状态
    cleared_count = 0
    for machine in machines:
        # 如果当前机器没有辅助机台，或者辅助机台ID为空，则跳过
        if not machine.auxiliary_machine or machine.auxiliary_machine.strip() == "":
            continue

        aux_id = machine.auxiliary_machine.strip()

        # 查找辅助机台对象
        aux_machine = machine_map.get(aux_id)

        if not aux_machine:
            # 如果辅助机台ID在列表中不存在，也视为无效，清空并记录警告
            logger.warning(
                f"机器 [{machine.id}] 的辅助机台 [{aux_id}] 在机器列表中不存在。已将其辅助机台关系清空。"
            )
            machine.auxiliary_machine = ""
            cleared_count += 1
        elif aux_machine.is_down == 1:
            # 如果辅助机台处于停台状态 (is_down=1)，则清空当前机器的辅助机台字段
            logger.info(
                f"机器 [{machine.id}] 的辅助机台 [{aux_id}] 处于停台状态。"
                f"正在将机器 [{machine.id}] 的辅助机台关系清空。"
            )
            machine.auxiliary_machine = ""
            cleared_count += 1

    if cleared_count > 0:
        logger.info(f"辅助机台关系后处理完成，共清理了 {cleared_count} 个无效的辅助关系。")
    else:
        logger.info("辅助机台关系后处理完成，未发现因停台或不存在导致的无效关系。")
    # --- END: 新增逻辑结束 ---
    logger.info(f"机器数据处理完成，共生成 {len(machines)} 台机器")

    # ---------------------- 处理订单数据 ----------------------
    orders = []
    # 新增same_number_order到必要列列表
    required_order_cols = ['id', 'due_time', 'machine_type', 'color', 'priority',
                           'production_time', 'order_type', 'machine_assign', 'fluorescence',
                           'same_number_order']
    missing_cols = [col for col in required_order_cols if col not in order_df.columns]
    if missing_cols:
        logger.error(f"Order表缺少必要列：{missing_cols}")
        return machines, []

    for idx, row in order_df.iterrows():
        try:
            order_id = str(row['id']).strip()
            if not order_id:
                logger.warning(f"跳过空订单ID（行号：{idx + 2}）")
                continue

            # 1. 解析交期时间
            due_time_in_seconds = 0
            due_time_value = row['due_time']
            try:
                due_time_in_seconds = float(due_time_value)
            except (ValueError, TypeError):
                try:
                    parsed_date = pd.to_datetime(due_time_value).date()
                    due_datetime = datetime.datetime.combine(parsed_date, datetime.time.min)
                    due_time_in_seconds = due_datetime.timestamp() - SCHEDULING_START_TIMESTAMP
                except Exception as e:
                    logger.warning(f"订单 {order_id} 交期解析失败（{due_time_value}），设为0：{str(e)}")

            # 2. 解析生产时长
            production_time = float(row['production_time']) if not pd.isna(row['production_time']) else 0.0
            if production_time <= 0:
                logger.warning(f"订单 {order_id} 生产时长不合法（{production_time}），设为默认1秒")
                production_time = 1.0

            # 3. 解析指定机器
            machine_assign = str(row['machine_assign']).strip() if not pd.isna(row['machine_assign']) else ""
            machine_assign = machine_assign.lower() if machine_assign else ""

            # 4. 解析颜色列表
            order_color_list = []
            raw_color = str(row['color']).strip() if not pd.isna(row['color']) else ""
            try:
                if raw_color:
                    parsed_color = ast.literal_eval(raw_color)
                    if isinstance(parsed_color, list):
                        order_color_list = [str(item).strip() for item in parsed_color if str(item).strip()]
                    else:
                        order_color_list = [str(parsed_color).strip()]
            except:
                order_color_list = [raw_color] if raw_color and not raw_color.isspace() else []

            if not order_color_list:
                order_color_list = ['未知颜色']
                logger.warning(f"订单 {order_id} 无有效颜色，设为['未知颜色']")

            # 5. 校验非紧急订单颜色数量
            order_type = str(row['order_type']).strip()
            if order_type != '紧急' and len(order_color_list) > 1:
                logger.error(f"订单 {order_id} 为{order_type}类型，不允许多颜色（当前：{order_color_list}）")
                return machines, []

            # 6. 解析荧光属性
            fluorescence = False
            fluorescence_val = row['fluorescence']
            try:
                if isinstance(fluorescence_val, str):
                    fluorescence_str = fluorescence_val.strip().lower()
                    fluorescence = fluorescence_str in ['是', 'true', '1', 'yes']
                elif isinstance(fluorescence_val, (int, float)):
                    fluorescence = bool(fluorescence_val)
                else:
                    fluorescence = bool(fluorescence_val)
            except Exception as e:
                logger.warning(f"订单 {order_id} 荧光属性解析失败，默认设为False：{str(e)}")

            # 7. 调整优先级
            original_priority = float(row['priority']) if not pd.isna(row['priority']) else 0.0
            adjusted_priority = original_priority

            # 按订单类型和荧光属性调整
            if order_type == '紧急':
                adjusted_priority += 300 if not fluorescence else 200
            else:
                adjusted_priority += 100 if not fluorescence else 0

            # 按指定机器调整（非all的订单+1000）
            if machine_assign and machine_assign != 'all':
                adjusted_priority += 1000

            # 8. 新增：解析同物料订单列表
            same_number_order = []  # 默认空列表
            same_order_val = row['same_number_order']
            try:
                if pd.notna(same_order_val):
                    raw_same_order = str(same_order_val).strip()
                    if raw_same_order:
                        # 尝试用ast解析列表格式（如["O1", "O2"]）
                        parsed_same_order = ast.literal_eval(raw_same_order)
                        if isinstance(parsed_same_order, list):
                            same_number_order = [str(item).strip() for item in parsed_same_order if str(item).strip()]
                        else:
                            # 若不是列表，按逗号分割（如"O1,O2,O3"）
                            same_number_order = [item.strip() for item in raw_same_order.split(',') if item.strip()]
            except Exception as e:
                logger.warning(f"订单 {order_id} 同物料订单列表解析失败，设为空列表：{str(e)}")

            # 创建订单对象（新增same_number_order参数）
            order = Order(
                id=order_id,
                due_time=due_time_in_seconds,
                machine_type=str(row['machine_type']).strip(),
                color=order_color_list,
                priority=adjusted_priority,
                production_time=production_time,
                order_type=order_type,
                machine_assign=machine_assign,
                fluorescence=fluorescence,
                same_number_order=same_number_order  # 新增字段赋值
            )
            orders.append(order)
        except Exception as e:
            logger.error(f"处理订单数据失败（行号：{idx + 2}）：{str(e)}", exc_info=True)
            continue

    logger.info(f"订单数据处理完成，共生成 {len(orders)} 个订单")
    return machines, orders
# 更新虚拟订单
def adjust_fixed_machine_orders(orders: List[Order], machines: List[Machine], threshold: float = 10000.0) -> List[
    Order]:
    """
    调整固定机台订单的属性以匹配其指定机器的信息，生成虚拟订单列表。

    颜色调整逻辑优化：
    1. 若订单的颜色中至少有一种在目标机器上满足优先级 < threshold → 保留原始颜色
    2. 若所有颜色都不满足（完全无法匹配）→ 改为目标机器优先级最低的颜色
    3. 机器类型和荧光属性仍强制同步（确保基础匹配）
    """
    virtual_orders = []
    machine_dict = {m.id: m for m in machines}  # 机器ID映射

    for order in orders:
        virtual_order = deepcopy(order)
        machine_assign = virtual_order.machine_assign.strip() if virtual_order.machine_assign else ""

        if machine_assign and machine_assign.lower() != "all":
            target_machine = machine_dict.get(machine_assign)
            if not target_machine:
                logger.warning(f"订单 '{virtual_order.id}' 指定的机器 '{machine_assign}' 不存在，跳过调整")
                virtual_orders.append(virtual_order)
                continue

            # 1. 强制同步机器类型（必须匹配）
            if virtual_order.machine_type != target_machine.type:
                original_type = virtual_order.machine_type
                virtual_order.machine_type = target_machine.type
                logger.info(f"订单 '{virtual_order.id}' 机器类型从 '{original_type}' 调整为 '{target_machine.type}'")

            # 2. 强制同步荧光属性（必须匹配）
            if virtual_order.fluorescence != target_machine.fluorescence:
                original_fluo = virtual_order.fluorescence
                virtual_order.fluorescence = target_machine.fluorescence
                logger.info(
                    f"订单 '{virtual_order.id}' 荧光属性从 '{original_fluo}' 调整为 '{target_machine.fluorescence}'")

            # 3. 颜色调整：仅完全不匹配时才修改
            if target_machine.color_priority:
                # 检查订单现有颜色是否有至少一种满足机器优先级条件
                has_matched_color = any(
                    target_machine.color_priority.get(col, float("inf")) < threshold
                    for col in virtual_order.color
                )

                if not has_matched_color:
                    # 所有颜色都不匹配 → 改为机器最优颜色
                    min_cost_color = min(
                        target_machine.color_priority.items(),
                        key=lambda x: x[1]
                    )[0]
                    original_color = virtual_order.color
                    virtual_order.color = [min_cost_color]
                    logger.info(
                        f"订单 '{virtual_order.id}' 颜色完全不匹配，从 '{original_color}' 调整为机器最优颜色 '{min_cost_color}'")
                else:
                    # 存在匹配颜色 → 保留原始颜色
                    logger.info(f"订单 '{virtual_order.id}' 存在可匹配颜色 '{virtual_order.color}'，颜色不调整")
            else:
                logger.warning(f"订单 '{virtual_order.id}' 目标机器无颜色优先级配置，颜色未调整")

            virtual_orders.append(virtual_order)

        else:
            # 未指定机器的订单，直接添加
            virtual_orders.append(virtual_order)
            logger.debug(f"订单 '{virtual_order.id}' 未指定机器，不调整")

    logger.info(f"虚拟订单调整完成，共 {len(virtual_orders)} 个订单")
    return virtual_orders
# 根据机器开机时间，调整优先级函数
def adjust_machine_color_priority(machines: List[Machine]) -> List[Machine]:
    """
    根据机器的startup_time调整color_priority：
    1. 找出所有startup_time最小的机器（基准机器）
    2. 对其他机器，在其现有color_priority的每个值上增加100
    """
    if not machines:
        return []

    # 复制机器列表避免修改原始对象
    adjusted_machines = deepcopy(machines)

    # 找出最小的startup_time
    min_startup_time = min(m.startup_time for m in adjusted_machines)

    # 筛选出所有具有最小startup_time的机器（基准机器）
    base_machine_ids = {
        m.id for m in adjusted_machines
        if m.startup_time == min_startup_time
    }

    # 调整非基准机器的color_priority
    for machine in adjusted_machines:
        if machine.id not in base_machine_ids:
            # 对每个颜色的优先级增加100
            updated_priorities = {
                color: priority + 100
                for color, priority in machine.color_priority.items()
            }
            machine.color_priority = updated_priorities

    return adjusted_machines

from typing import List, Dict
# 假设 Machine 和 Order 是已定义的类，包含相关字段

def extract_machine_assignments(
        machines: List[Machine],
        orders: List[Order],
        *,
        threshold: float = 10000.0
) -> Dict[str, List[str]]:
    """
    计算每个订单的可用机器列表
    规则：
    - 固定机台订单：仅保留指定机器（忽略停台状态），需满足类型、荧光、颜色优先级条件
    - 非固定机台订单：筛选满足类型、荧光、颜色优先级条件的不停台机器（is_down=0）
    :param machines: 机器列表
    :param orders: 订单列表
    :param threshold: 颜色优先级阈值
    :return: 订单ID -> 可用机器ID列表的映射
    """
    order_machine_assignments = {}

    for order in orders:
        machine_assign = order.machine_assign.strip().lower() if order.machine_assign else ""
        available_machines = []

        if machine_assign and machine_assign != "all":
            # 固定机台订单：仅检查指定机器
            assigned_machine = next((m for m in machines if m.id == machine_assign), None)
            if not assigned_machine:
                logger.warning(f"订单 {order.id} 指定的机器 {machine_assign} 不存在")
            else:
                # 检查类型匹配
                if assigned_machine.type != order.machine_type:
                    logger.warning(f"订单 {order.id} 与机器 {machine_assign} 类型不匹配（订单：{order.machine_type}，机器：{assigned_machine.type}）")
                # 检查荧光匹配
                elif assigned_machine.fluorescence != order.fluorescence:
                    logger.warning(f"订单 {order.id} 与机器 {machine_assign} 荧光属性不匹配")
                # 检查颜色优先级
                elif not any(assigned_machine.color_priority.get(col, float("inf")) < threshold for col in order.color):
                    logger.warning(f"订单 {order.id} 与机器 {machine_assign} 颜色优先级不满足阈值")
                else:
                    available_machines = [assigned_machine.id]
                    # 停台警告
                    if assigned_machine.is_down == 1:
                        logger.warning(f"订单 {order.id} 指定的机器 {machine_assign} 处于停台状态，但仍保留为可用机器")
        else:
            # 非固定机台订单：筛选不停台且满足条件的机器
            for machine in machines:
                # 跳过停台机器
                if machine.is_down == 1:
                    logger.debug(f"订单 {order.id} 跳过停台机器 {machine.id}")
                    continue
                # 检查类型匹配
                if machine.type != order.machine_type:
                    continue
                # 检查荧光匹配
                if machine.fluorescence != order.fluorescence:
                    logger.debug(f"订单 {order.id} 与机器 {machine.id} 荧光属性不匹配")
                    continue
                # 检查颜色优先级
                if any(machine.color_priority.get(col, float("inf")) < threshold for col in order.color):
                    available_machines.append(machine.id)
                else:
                    logger.debug(f"订单 {order.id} 与机器 {machine.id} 颜色优先级不满足阈值")

        order_machine_assignments[order.id] = available_machines
        logger.debug(f"订单 {order.id} 可用机器：{available_machines}")

    logger.info(f"所有订单可用机器计算完成，共处理 {len(order_machine_assignments)} 个订单")
    return order_machine_assignments


def extract_costs(machines: List[Machine], orders: List[Order]) -> Dict[str, Dict[str, float]]:
    """
    提取每个订单在每个机器上的生产成本并存储在 cij 数据结构中。
    支持订单颜色为列表（如 ['浅色', '深色']），选择颜色列表中优先级最低的成本。
    新增逻辑：对same_number_order非空的订单，将其可排产且有辅助机台的机器的cij设为-1e6
    """
    # ========== 原有逻辑 ==========
    cij = {}
    for order in orders:
        cij[order.id] = {}  # 为每个订单创建一个子字典
        for machine in machines:
            if machine.type == order.machine_type:  # 仅考虑机器类型匹配的情况
                # 处理颜色列表，选择优先级最低的成本
                color_cost = min(
                    machine.color_priority.get(col, HIGH_COST) for col in order.color
                ) if order.color else HIGH_COST
                total_cost = color_cost  # 总成本为最低颜色优先级成本
                cij[order.id][machine.id] = total_cost

    # ========== 新增：处理same_number_order非空的订单 ==========
    # 1. 先获取所有订单的可排产机器列表
    available_machines_map = extract_machine_assignments(machines, orders)

    # 2. 遍历所有订单，筛选same_number_order非空的订单
    for order in orders:
        order_id = order.id
        # 跳过same_number_order为空的订单
        if not order.same_number_order:
            continue

        # 3. 获取当前订单的可排产机器列表
        available_machine_ids = available_machines_map.get(order_id, [])
        if not available_machine_ids:
            logger.debug(f"订单 {order_id} 无可用排产机器，跳过cij修改")
            continue

        # 4. 筛选可排产机器中auxiliary_machine非空的机器ID
        target_machine_ids = []
        for machine_id in available_machine_ids:
            # 找到对应的机器对象
            machine = next((m for m in machines if m.id == machine_id), None)
            if machine and machine.auxiliary_machine.strip() != "":
                target_machine_ids.append(machine_id)

        # 5. 将这些机器的cij值设为-1e6
        if target_machine_ids:
            logger.info(f"订单 {order_id}（同物料订单非空）将以下机器cij设为-1e6：{target_machine_ids}")
            for machine_id in target_machine_ids:
                # 确保机器在cij中存在（类型匹配才会有）
                if machine_id in cij[order_id]:
                    cij[order_id][machine_id] += -1e8
                    # print("🐕🐕🐕", cij)
                else:
                    logger.warning(f"订单 {order_id} 的机器 {machine_id} 不在原始cij中（类型不匹配），跳过修改")

    return cij


import copy
from collections import defaultdict
from typing import List, Dict, Any, Tuple, Set


# 假设 Machine, Order 和 logger 已经定义

def update_cij_by_production_sequence(
        machines: List[Machine],
        orders: List[Order],
        current_result: Dict,
        original_cij: Dict[str, Dict[str, float]]
) -> Dict[str, Dict[str, float]]:
    """
    根据生产序列、辅助机台和同物料订单规则更新cij值
    核心规则：
    1. 筛选有辅助机台且在生产序列中的机器
    2. 若机器/辅助机台有订单分配：
       - **【新增特例】** 若机台对完美匹配一个订单家族中的两个订单，且该家族总数>2，则还原这对机台对该家族所有订单的cij为初始值。
       - 分配订单并非全部为非同物料订单 → 目标订单在该机器/辅助机台的cij减1e8
       - 分配订单全部为非同物料订单 → 所有同物料订单在该机器/辅助机台的cij加1e8
    3. 适配双向辅助机台（A是B的辅助机台则B必是A的）+ 订单唯一分配规则
    """
    # 深拷贝原始cij，避免修改原数据
    updated_cij = copy.deepcopy(original_cij)

    # 1. 预处理：构建快速查询映射
    machine_id_to_obj = {m.id: m for m in machines}
    order_id_to_obj = {o.id: o for o in orders}
    production_sequence = current_result.get('production_sequence', defaultdict(list))

    # 2. 防重复标记
    processed_machine_pairs: Set[Tuple[str, str]] = set()
    processed_order_machine: Set[Tuple[str, str]] = set()

    # 3. 筛选目标机器
    target_machine_ids = [
        m_id for m_id in production_sequence.keys()
        if m_id in machine_id_to_obj and machine_id_to_obj[m_id].auxiliary_machine.strip() != ""
    ]
    logger.info(f"筛选出有辅助机台且已排产的机器数量：{len(target_machine_ids)}")

    # 4. 遍历目标机器执行调整
    for main_machine_id in target_machine_ids:
        # ... (前面的代码逻辑保持不变，直到进入 4.3 节) ...
        main_machine = machine_id_to_obj[main_machine_id]
        aux_machine_id = main_machine.auxiliary_machine.strip()

        if not aux_machine_id or aux_machine_id not in machine_id_to_obj:
            continue

        machine_pair = tuple(sorted([main_machine_id, aux_machine_id]))
        if machine_pair in processed_machine_pairs:
            continue
        processed_machine_pairs.add(machine_pair)

        main_orders = production_sequence.get(main_machine_id, [])
        aux_orders = production_sequence.get(aux_machine_id, []) if aux_machine_id else []
        all_used_orders = list(set(main_orders + aux_orders))

        if not all_used_orders:
            continue
        logger.info(f"处理机器对[{machine_pair}]，已分配订单：{all_used_orders}")

        all_orders_are_non_same_number = True
        valid_used_orders = []
        for order_id in all_used_orders:
            order = order_id_to_obj.get(order_id)
            if not order:
                continue
            valid_used_orders.append(order)
            if bool(order.same_number_order):
                all_orders_are_non_same_number = False

        if not valid_used_orders:
            continue

        # 4.3 确定调整规则和目标订单
        target_machine_ids_for_adj = [main_machine_id, aux_machine_id]
        if not all_orders_are_non_same_number:
            # --- NEW: 开始新增的“完美匹配”特例判断 ---
            is_perfect_match = False
            # 条件1：机台对上恰好分配了2个订单
            if len(all_used_orders) == 2:
                order1 = valid_used_orders[0]
                order2 = valid_used_orders[1]
                # 条件2：这2个订单互为同物料订单
                # 条件3：这个物料家族的总订单数 > 2
                if order1.id in order2.same_number_order and (len(order1.same_number_order) + 1) > 2:
                    is_perfect_match = True

                    logger.info(
                        f"检测到“完美匹配”场景：机台对[{machine_pair}]与同物料订单[{order1.id}, {order2.id}]匹配，"
                        f"且该家族总数 > 2。将还原这对机台对该家族所有订单的cij。"
                    )

                    # 确定目标订单：这个家族的所有成员
                    target_order_ids_for_revert = set(order1.same_number_order)
                    target_order_ids_for_revert.add(order1.id)

                    # 执行还原操作
                    for order_id in target_order_ids_for_revert:
                        for machine_id in target_machine_ids_for_adj:
                            # 确保原始cij和当前cij中都有记录，防止KeyError
                            if machine_id in updated_cij.get(order_id, {}) and \
                                    machine_id in original_cij.get(order_id, {}):

                                original_val = original_cij[order_id][machine_id]
                                current_val = updated_cij[order_id][machine_id]
                                if original_val != current_val:
                                    updated_cij[order_id][machine_id] = original_val
                                    logger.debug(
                                        f"还原cij | 订单[{order_id}] 机器[{machine_id}] | 值: {current_val:.2f} → {original_val:.2f}")

            # --- END: 新增逻辑结束 ---

            # MODIFIED: 只有在不是“完美匹配”的情况下，才执行原来的奖励逻辑
            if not is_perfect_match:
                # 规则1：分配订单并非全部为非同物料订单 → 目标订单（该订单+其同物料订单）cij减1e8
                adjust_value = -1e8
                target_order_ids = set()
                for order in valid_used_orders:
                    target_order_ids.add(order.id)
                    target_order_ids.update(order.same_number_order)

                target_order_ids = [oid for oid in target_order_ids if oid in updated_cij]
                logger.info(
                    f"机器对[{machine_pair}]分配的订单包含同物料订单 → "
                    f"调整{len(target_order_ids)}个订单的cij，调整值：{adjust_value}"
                )
                # (后续的执行调整部分会处理target_order_ids和adjust_value)
            else:
                # 如果是完美匹配，就不需要再做任何调整了，清空目标列表
                target_order_ids = []

        else:
            # 规则2：分配订单全部为非同物料订单 → 所有同物料订单cij加1e8
            adjust_value = 1e8
            target_order_ids = [
                o.id for o in orders
                if bool(o.same_number_order) and o.id in updated_cij
            ]
            logger.info(
                f"机器对[{machine_pair}]分配的订单全部为非同物料订单 → "
                f"调整{len(target_order_ids)}个同物料订单的cij，调整值：{adjust_value}"
            )

        # 4.4 执行cij调整（避免重复调整）- 这部分逻辑可以复用
        # 注意：如果是完美匹配场景，target_order_ids为空，这里不会执行
        if target_order_ids:
            for order_id in target_order_ids:
                for machine_id in target_machine_ids_for_adj:
                    if machine_id not in updated_cij.get(order_id, {}):
                        continue
                    combo_key = (order_id, machine_id)
                    if combo_key in processed_order_machine:
                        continue

                    original_val = updated_cij[order_id][machine_id]
                    updated_cij[order_id][machine_id] = original_val + adjust_value
                    processed_order_machine.add(combo_key)
                    logger.debug(
                        f"调整完成 | 订单[{order_id}] 机器[{machine_id}] | "
                        f"原值：{original_val:.2f} → 新值：{updated_cij[order_id][machine_id]:.2f}"
                    )

    logger.info(
        f"cij更新完成 | 处理机器对数量：{len(processed_machine_pairs)} | "
        f"处理订单-机器组合数量：{len(processed_order_machine)}"
    )

    return updated_cij


def classify_orders(orders: List[Order]) -> Dict[str, List[Order]]:
    """
    根据订单类型将订单分成三类：紧急类订单、固定正常类订单和正常订单。
    返回一个字典，包含三类订单的列表。
    """
    classified_orders = {
        'urgent': [],  # 紧急类订单
        'fixed_normal': [],  # 固定正常类订单
        'normal': []  # 正常订单
    }
    for order in orders:
        if order.order_type == '紧急':
            classified_orders['urgent'].append(order)
        elif order.order_type == '固定正常':
            classified_orders['fixed_normal'].append(order)
        else:
            classified_orders['normal'].append(order)
    return classified_orders
# --- 紧急订单优化排产函数 ---
def solve_urgent_orders_optimized(
    machines: List[Machine],
    urgent_orders: List[Order],
    orders:List[Order],
    cij: Dict,
    lambda_param1: float = -10,
    lambda_param2: float = 1,
    lambda_param3: float = 1,
    batch_size: int = 1  # 每批最大订单数量
) -> Tuple[Dict, float]:
    """
    优化的紧急订单排产函数，采用分批次、按机器类型和颜色分组的策略加速求解
    """
    # 深拷贝机器列表，避免修改原始数据
    machines_copy = deepcopy(machines)
    # 初始化结果字典
    initial_result = {
        "machine_assignment": {},
        "production_sequence": defaultdict(list),
        "delay": {},
        "total_cost": 0.0
    }
    current_result = deepcopy(initial_result)
    all_orders = orders
    # 1. 按机器类型分组
    machine_type_groups = defaultdict(list)
    for m in machines_copy:
        machine_type_groups[m.type].append(m)

    # 2. 按机器类型处理
    for machine_type, type_machines in machine_type_groups.items():
        logger.info(f"开始处理机器类型[{machine_type}]的紧急订单")

        # 2.1 按颜色分类订单（紧急订单可能有多个颜色）
        color_orders = defaultdict(list)
        for order in urgent_orders:
            if order.machine_type != machine_type:
                continue
            # 紧急订单可能有多个颜色，用第一个颜色作为分组依据
            color = order.color[0] if order.color else "未知颜色"
            color_orders[color].append(order)

        # 2.2 确定颜色排产顺序（按订单数量降序）
        sorted_colors = sorted(
            color_orders.keys(),
            key=lambda c: len(color_orders[c]),
            reverse=True
        )
        logger.info(f"机器类型[{machine_type}]的紧急订单颜色排产顺序：{sorted_colors}")

        # 2.3 逐颜色排产
        for color in sorted_colors:
            orders = color_orders[color]
            total_orders = len(orders)
            logger.info(f"处理颜色[{color}]的紧急订单，共{total_orders}个")

            # # 2.3.1 二次筛选机器
            # filtered_machines = filter_machines_for_color(type_machines, color, total_orders)
            # logger.info(f"筛选后的机器个数：{len(filtered_machines)}")
            # if not filtered_machines:
            #     logger.error(f"颜色[{color}]无可用机器，跳过该颜色紧急订单")
            #     continue

            # 2.3.2 按优先级排序订单（便于分批处理）
            orders_sorted = sorted(orders, key=lambda x: x.priority, reverse=True)

            # 2.3.3 判断是否需要分批处理
            if total_orders <= batch_size:
                # 订单数量少，直接处理
                sub_result, sub_cost = solve_urgent_orders_base(
                    type_machines,
                    orders_sorted,
                    current_result, # 传入当前结果作为基础
                    cij,
                    lambda_param1,
                    lambda_param2,
                    lambda_param3
                )
                current_result = sub_result
                update_machines_from_result(type_machines, current_result, orders_sorted)
                update_machine_startup_costs(type_machines, current_result)
                cij = update_cij_by_production_sequence(type_machines, all_orders, current_result, cij)
                logger.info(f"颜色[{color}]紧急订单处理完成，成本: {sub_cost:.2f}")
            else:
                # 订单数量多，分批处理
                logger.info(f"颜色[{color}]紧急订单数量超过{batch_size}，开始分批处理")

                # 计算需要的批次数（向上取整）
                num_batches = (total_orders + batch_size - 1) // batch_size
                logger.info(f"共分为{num_batches}批，每批不超过{batch_size}个订单")

                # 分批处理订单
                for batch_idx in range(num_batches):
                    # 计算当前批次的订单范围
                    start_idx = batch_idx * batch_size
                    end_idx = min((batch_idx + 1) * batch_size, total_orders)
                    batch_orders = orders_sorted[start_idx:end_idx]
                    logger.info(f"处理第{batch_idx + 1}/{num_batches}批紧急订单，数量: {len(batch_orders)}")

                    # 求解当前批次的订单排产
                    sub_result, sub_cost = solve_urgent_orders_base(
                        type_machines,
                        batch_orders,
                        current_result,  # 基于前序结果继续排产
                        cij,
                        lambda_param1,
                        lambda_param2,
                        lambda_param3
                    )

                    # 每批处理完成后立即更新结果和机器状态
                    current_result = sub_result
                    update_machines_from_result(type_machines, current_result, batch_orders)
                    update_machine_startup_costs(type_machines, current_result)
                    cij = update_cij_by_production_sequence(type_machines, all_orders, current_result, cij)
                    logger.info(f"第{batch_idx + 1}批紧急订单处理完成，本批成本: {sub_cost:.2f}")

    final_objective = current_result["total_cost"]
    return current_result, final_objective, cij
# def solve_urgent_orders_base(
#         machines: List[Machine],
#         urgent_orders: List[Order],
#         base_result: Dict,  # 基础结果，用于累积排产
#         lambda_param1: float = -10,
#         lambda_param2: float = 0.1,
#         lambda_param3: float = 10
# ) -> Tuple[Dict, float]:
#     """
#     紧急订单基础求解函数，作为分批处理的核心单元
#     接收当前批次订单和基础结果，返回包含本批次结果的累积结果
#     """
#     # 初始化模型
#     model = scip.Model("UrgentOrderScheduling_Base")
#     logger.debug(f"开始求解批次紧急订单，共{len(urgent_orders)}个订单")
#
#     # 启用冲突分析（关键：用于诊断不可行性）
#     # model.setBoolParam("conflict/enable", True)
#     # # model.setBoolParam("conflict/printreason", True)  # 打印冲突原因
#     # model.setIntParam("conflict/maxrounds", 100)  # 最大冲突分析轮次
#
#     # 预处理：提取可生产机器集合和生产成本
#     order_machines = extract_machine_assignments(machines, urgent_orders)
#
#     # 新增：输出紧急订单的可分配机器信息（仅筛选目标订单）
#     logger.info("紧急订单可分配机器列表：")
#     for order_id, machine_ids in order_machines.items():
#         # 查找订单对象
#         order = next((o for o in urgent_orders if o.id == order_id), None)
#         if order:
#             logger.info(
#                 f"订单ID: {order_id} | 类型: {order.order_type} | 优先级: {order.priority} | "
#                 f"颜色: {order.color} | 荧光: {'有' if order.fluorescence else '无'} | "
#                 f"可分配机器ID: {machine_ids if machine_ids else '无可用机器'}"
#             )
#             # 检查是否存在无可用机器的订单（常见不可行原因）
#             if not machine_ids:
#                 logger.error(f"订单{order_id}无可用机器，可能导致不可行解！")
#
#     cij = extract_costs(machines, urgent_orders)
#     # 索引映射
#     order_list = urgent_orders
#     machine_list = machines
#     order_idx = {order.id: i for i, order in enumerate(order_list)}
#     machine_idx = {machine.id: j for j, machine in enumerate(machine_list)}
#     M = 1e10  # 大M常数
#
#     # 1. 定义决策变量（省略，与原代码一致）
#     # x_ij: 订单i是否由机器j生产
#     x = {}
#     for i, order in enumerate(order_list):
#         order_id = order.id
#         valid_machines = order_machines[order_id]
#         for j, machine in enumerate(machine_list):
#             if machine.id in valid_machines:
#                 x[(i, j)] = model.addVar(vtype="B", name=f"x_{i}_{j}")
#             else:
#                 x[(i, j)] = model.addVar(vtype="B", name=f"x_{i}_{j}", lb=0, ub=0)
#
#     # z变量：订单i在机器j上是否排在i'之前（省略，与原代码一致）
#     z = {}
#     for j in range(len(machine_list)):
#         valid_i = [i for i, order in enumerate(order_list)
#                    if machine_list[j].id in order_machines[order.id]]
#         for i_idx, i in enumerate(valid_i):
#             for i_prime in valid_i[i_idx + 1:]:
#                 z_key1 = (j, i, i_prime)
#                 z[z_key1] = model.addVar(vtype="B", name=f"z_{j}_{i}_{i_prime}")
#                 z_key2 = (j, i_prime, i)
#                 z[z_key2] = model.addVar(vtype="B", name=f"z_{j}_{i_prime}_{i}")
#                 model.addCons(z[z_key1] + z[z_key2] <= 1, name=f"z_mutex_{j}_{i}_{i_prime}")
#
#     # 自循环约束（省略，与原代码一致）
#     for j in range(len(machine_list)):
#         valid_i = [i for i, order in enumerate(order_list)
#                    if machine_list[j].id in order_machines[order.id]]
#         for i in valid_i:
#             z_key = (j, i, i)
#             z[z_key] = model.addVar(vtype="B", name=f"z_{j}_{i}_{i}")
#             model.addCons(z[z_key] == 0, name=f"z_self_loop_{j}_{i}")
#
#     # 辅助变量（省略，与原代码一致）
#     y = {j: model.addVar(vtype="B", name=f"y_{j}") for j in range(len(machine_list))}
#     u = {i: model.addVar(vtype="B", name=f"u_{i}") for i in range(len(order_list))}
#     delay = {i: model.addVar(vtype="C", name=f"delay_{i}", lb=0) for i in range(len(order_list))}
#
#     # 2. 目标函数（省略，与原代码一致）
#     startup_cost = lambda_param1 * scip.quicksum(
#         y[j] * machine_list[j].startup_cost for j in range(len(machine_list))
#     )
#     production_cost = lambda_param2 * scip.quicksum(
#         x[(i, j)] * cij[order_list[i].id][machine_list[j].id]
#         for i in range(len(order_list))
#         for j in range(len(machine_list))
#         if (i, j) in x and machine_list[j].id in order_machines[order_list[i].id]
#     )
#     delay_penalty = lambda_param3 * scip.quicksum(delay[i] for i in range(len(order_list)))
#     model.setObjective(startup_cost + production_cost + delay_penalty, "minimize")
#
#     # 3. 约束条件（省略，与原代码一致）
#     # 3.1 每个订单仅分配给一台有效机器
#     for i, order in enumerate(order_list):
#         valid_j = [j for j, m in enumerate(machine_list) if m.id in order_machines[order.id]]
#         cons = model.addCons(
#             scip.quicksum(x[(i, j)] for j in valid_j) == 1,
#             name=f"order_assignment_{i}"
#         )
#         # 标记关键约束便于排查
#         # cons.setData("type", "order_assignment")
#         # cons.setData("order_id", order.id)
#
#     # 3.2 机器使用状态关联（省略，与原代码一致）
#     for j in range(len(machine_list)):
#         model.addCons(
#             y[j] <= scip.quicksum(x[(i, j)] for i in range(len(order_list)) if (i, j) in x),
#             name=f"machine_use1_{j}"
#         )
#         model.addCons(
#             scip.quicksum(x[(i, j)] for i in range(len(order_list)) if (i, j) in x) <= M * y[j],
#             name=f"machine_use2_{j}"
#         )
#
#     # 3.3 优先级约束（省略，与原代码一致）
#     for j in range(len(machine_list)):
#         valid_i = [i for i, order in enumerate(order_list)
#                    if machine_list[j].id in order_machines[order.id]]
#         for i in valid_i:
#             for i_prime in valid_i:
#                 if i == i_prime or order_list[i].priority == order_list[i_prime].priority:
#                     continue
#                 z_key = (j, i, i_prime)
#                 if z_key not in z:
#                     continue
#                 r_i = order_list[i].priority
#                 r_ip = order_list[i_prime].priority
#                 model.addCons(
#                     min(1, r_ip - r_i) <= z[z_key] + M * (2 - x[(i, j)] - x[(i_prime, j)]),
#                     name=f"priority1_{j}_{i}_{i_prime}"
#                 )
#
#     # 3.4 订单顺序约束（省略，与原代码一致）
#     for j in range(len(machine_list)):
#         valid_i = [i for i, order in enumerate(order_list)
#                    if machine_list[j].id in order_machines[order.id]]
#         for i in valid_i:
#             for i_prime in valid_i:
#                 if i == i_prime:
#                     continue
#                 z_key1 = (j, i, i_prime)
#                 z_key2 = (j, i_prime, i)
#                 if z_key1 not in z or z_key2 not in z:
#                     continue
#                 model.addCons(
#                     2 * (z[z_key1] + z[z_key2]) <= x[(i, j)] + x[(i_prime, j)],
#                     name=f"sequence1_{j}_{i}_{i_prime}"
#                 )
#                 model.addCons(
#                     x[(i, j)] + x[(i_prime, j)] <= z[z_key1] + z[z_key2] + 1,
#                     name=f"sequence2_{j}_{i}_{i_prime}"
#                 )
#
#     # 3.5 延误时间约束（省略，与原代码一致）
#     for i in range(len(order_list)):
#         order = order_list[i]
#         completion_time = scip.quicksum(
#             (scip.quicksum(
#                 order_list[i_prime].production_time * z[(j, i, i_prime)]
#                 for i_prime in range(len(order_list))
#                 if i_prime != i and (j, i, i_prime) in z
#             ) + x[(i, j)] * machine_list[j].startup_time)
#             for j in range(len(machine_list)) if (i, j) in x
#         ) + order.production_time
#         model.addCons(completion_time - order.due_time <= delay[i], name=f"delay_lower_{i}")
#         model.addCons(delay[i] <= completion_time - order.due_time + M * (1 - u[i]), name=f"delay_upper1_{i}")
#         model.addCons(delay[i] <= M * u[i], name=f"delay_upper2_{i}")
#
#     # 3.6 相同优先级订单时间约束（省略，与原代码一致）
#     for j in range(len(machine_list)):
#         valid_i = [i for i, order in enumerate(order_list)
#                    if machine_list[j].id in order_machines[order.id]]
#         priority_groups = defaultdict(list)
#         for i in valid_i:
#             priority_groups[order_list[i].priority].append(i)
#         for group in priority_groups.values():
#             for i in group:
#                 for i_prime in group:
#                     if i == i_prime:
#                         continue
#                     z_key = (j, i, i_prime)
#                     if z_key not in z:
#                         continue
#                     time_diff_expr = scip.quicksum(
#                         (z.get((j, i, s), 0) - z.get((j, i_prime, s), 0)) * order_list[s].production_time
#                         for s in valid_i
#                     )
#                     model.addCons(
#                         M * z[z_key] >= time_diff_expr,
#                         name=f"time_seq_{j}_{i}_{i_prime}"
#                     )
#
#     # 4. 求解模型
#     model.optimize()
#     status = model.getStatus()
#
#     # 关键修改：不可行性分析
#     if status == "infeasible":
#         logger.error("模型不可行！开始冲突分析...")
#
#         # # 执行冲突分析
#         # model.analyzeConflict()
#
#         # # 获取冲突约束并输出
#         # conflict_cons = model.getConflictConstraints()
#         # if conflict_cons:
#         #     logger.error(f"检测到{len(conflict_cons)}个冲突约束：")
#         #     for cons in conflict_cons:
#         #         cons_name = cons.getName()
#         #         # 解析约束名称获取相关信息
#         #         if "order_assignment" in cons_name:
#         #             order_id = cons.getData("order_id")
#         #             logger.error(f"订单分配约束冲突: {cons_name} (订单ID: {order_id}) - 可能无可用机器或分配逻辑矛盾")
#         #         elif "priority" in cons_name:
#         #             logger.error(f"优先级约束冲突: {cons_name} - 优先级设置可能矛盾")
#         #         elif "sequence" in cons_name:
#         #             logger.error(f"顺序约束冲突: {cons_name} - 订单顺序要求矛盾")
#         #         elif "delay" in cons_name:
#         #             logger.error(f"延误约束冲突: {cons_name} - 可能无法满足交期要求")
#         #         else:
#         #             logger.error(f"约束冲突: {cons_name}")
#         # else:
#         #     logger.error("未找到具体冲突约束，但模型不可行。可能原因：")
#         #     logger.error("1. 存在无可用机器的订单")
#         #     logger.error("2. 优先级约束相互矛盾")
#         #     logger.error("3. 交期要求无法满足（生产时间超过交期）")
#         #     logger.error("4. 机器类型与订单不匹配")
#
#         return base_result, base_result["total_cost"]
#
#     elif status != "optimal":
#         logger.warning(f"批次求解未找到最优解，状态: {status}")
#         return base_result, base_result["total_cost"]
#
#     # 5. 解析结果并与基础结果合并（省略，与原代码一致）
#     result = deepcopy(base_result)
#     current_cost = model.getObjVal()
#
#     # 5.1 合并机器分配
#     for i, order in enumerate(order_list):
#         for j, machine in enumerate(machine_list):
#             if (i, j) in x and model.getVal(x[(i, j)]) > 0.5:
#                 result["machine_assignment"][order.id] = machine.id
#
#     # 5.2 合并生产序列
#     order_map = {o.id: o for o in order_list}
#     for j, machine in enumerate(machine_list):
#         machine_id = machine.id
#         existing_sequence = result["production_sequence"].get(machine_id, [])
#         if model.getVal(y[j]) < 0.5:
#             continue
#         new_sequence = []
#         for i in range(len(order_list)):
#             if model.getVal(x[(i, j)]) < 0.5:
#                 continue
#             pos = sum(
#                 model.getVal(z[(j, i, ip)])
#                 for ip in range(len(order_list))
#                 if ip != i and (j, i, ip) in z
#             )
#             new_sequence.append((order_list[i].id, pos))
#         new_sequence_sorted = [item[0] for item in sorted(new_sequence, key=lambda x: x[1])]
#         result["production_sequence"][machine_id] = existing_sequence + new_sequence_sorted
#
#     # 5.3 合并延误时间
#     for i, order in enumerate(order_list):
#         result["delay"][order.id] = model.getVal(delay[i])
#
#     # 5.4 更新总成本
#     result["total_cost"] = base_result["total_cost"] + current_cost
#
#     model.freeProb()
#     return result, current_cost
def solve_urgent_orders_base(
        machines: List[Machine],
        urgent_orders: List[Order],
        base_result: Dict,  # 基础结果，用于累积排产
        cij: Dict,
        lambda_param1: float = -1e8,
        lambda_param2: float = 0.1,
        lambda_param3: float = 10
) -> Tuple[Dict, float]:
    """
    紧急订单基础求解函数，作为分批处理的核心单元
    接收当前批次订单和基础结果，返回包含本批次结果的累积结果
    """
    # 初始化模型
    model = scip.Model("UrgentOrderScheduling_Base")
    logger.debug(f"开始求解批次紧急订单，共{len(urgent_orders)}个订单")
    # 预处理：提取可生产机器集合和生产成本
    order_machines = extract_machine_assignments(machines, urgent_orders)

    # 新增：输出紧急订单的可分配机器信息（仅筛选目标订单）
    logger.info("紧急订单可分配机器列表（丰田190-多臂类型的深色无荧光订单）：")
    for order_id, machine_ids in order_machines.items():
        # 查找订单对象
        order = next((o for o in urgent_orders if o.id == order_id), None)
        if order:
            # 筛选条件：类型为丰田190-多臂、颜色为深色、无荧光
            if (order.order_type == "丰田190-多臂"
                    and order.color == "深色"
                    and not order.is_fluorescent):
                logger.info(
                    f"订单ID: {order_id} | 类型: {order.order_type} | 优先级: {order.priority} | "
                    f"颜色: {order.color} | 荧光: {'有' if order.is_fluorescent else '无'} | "
                    f"可分配机器ID: {machine_ids if machine_ids else '无可用机器'}"
                )
    # 索引映射
    order_list = urgent_orders
    machine_list = machines
    order_idx = {order.id: i for i, order in enumerate(order_list)}
    machine_idx = {machine.id: j for j, machine in enumerate(machine_list)}
    M = 1e10  # 大M常数

    # 1. 定义决策变量
    # x_ij: 订单i是否由机器j生产
    x = {}
    for i, order in enumerate(order_list):
        order_id = order.id
        valid_machines = order_machines[order_id]
        for j, machine in enumerate(machine_list):
            if machine.id in valid_machines:
                x[(i, j)] = model.addVar(vtype="B", name=f"x_{i}_{j}")
            else:
                x[(i, j)] = model.addVar(vtype="B", name=f"x_{i}_{j}", lb=0, ub=0)

    # z变量：订单i在机器j上是否排在i'之前
    z = {}
    for j in range(len(machine_list)):
        # 获取机器j可生产的订单索引
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        # 仅为i < i'的订单对创建z变量（减少变量数量）
        for i_idx, i in enumerate(valid_i):
            for i_prime in valid_i[i_idx + 1:]:
                z_key1 = (j, i, i_prime)  # i排在i'之前
                z[z_key1] = model.addVar(vtype="B", name=f"z_{j}_{i}_{i_prime}")
                z_key2 = (j, i_prime, i)  # i'排在i之前
                z[z_key2] = model.addVar(vtype="B", name=f"z_{j}_{i_prime}_{i}")
                # 互斥约束
                model.addCons(z[z_key1] + z[z_key2] <= 1, name=f"z_mutex_{j}_{i}_{i_prime}")

    # 自循环约束：i与i'相同则z=0
    for j in range(len(machine_list)):
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        for i in valid_i:
            z_key = (j, i, i)
            z[z_key] = model.addVar(vtype="B", name=f"z_{j}_{i}_{i}")
            model.addCons(z[z_key] == 0, name=f"z_self_loop_{j}_{i}")

    # 辅助变量
    y = {j: model.addVar(vtype="B", name=f"y_{j}") for j in range(len(machine_list))}  # 机器是否使用
    u = {i: model.addVar(vtype="B", name=f"u_{i}") for i in range(len(order_list))}  # 是否延误
    delay = {i: model.addVar(vtype="C", name=f"delay_{i}", lb=0) for i in range(len(order_list))}  # 延误时间

    # 2. 目标函数
    # 启动成本
    startup_cost = lambda_param1 * scip.quicksum(
        y[j] * machine_list[j].startup_cost for j in range(len(machine_list))
    )
    # 生产成本
    production_cost = lambda_param2 * scip.quicksum(
        x[(i, j)] * cij[order_list[i].id][machine_list[j].id]
        for i in range(len(order_list))
        for j in range(len(machine_list))
        if (i, j) in x and machine_list[j].id in order_machines[order_list[i].id]
    )
    # 延误惩罚
    delay_penalty = lambda_param3 * scip.quicksum(delay[i] for i in range(len(order_list)))

    # 总目标
    model.setObjective(startup_cost + production_cost + delay_penalty, "minimize")

    # 3. 约束条件
    # 3.1 每个订单仅分配给一台有效机器
    for i, order in enumerate(order_list):
        valid_j = [j for j, m in enumerate(machine_list) if m.id in order_machines[order.id]]
        model.addCons(
            scip.quicksum(x[(i, j)] for j in valid_j) == 1,
            name=f"order_assignment_{i}"
        )

    # 3.2 机器使用状态关联（y_j=1表示机器j被使用）
    for j in range(len(machine_list)):
        model.addCons(
            y[j] <= scip.quicksum(x[(i, j)] for i in range(len(order_list)) if (i, j) in x),
            name=f"machine_use1_{j}"
        )
        model.addCons(
            scip.quicksum(x[(i, j)] for i in range(len(order_list)) if (i, j) in x) <= M * y[j],
            name=f"machine_use2_{j}"
        )

    # 3.3 优先级约束
    for j in range(len(machine_list)):
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        for i in valid_i:
            for i_prime in valid_i:
                if i == i_prime:
                    continue
                z_key = (j, i, i_prime)
                if z_key not in z:
                    continue
                # 仅处理优先级不同的订单对
                if order_list[i].priority == order_list[i_prime].priority:
                    continue
                # 优先级高的订单应排在前面
                r_i = order_list[i].priority
                r_ip = order_list[i_prime].priority
                model.addCons(
                    min(1, r_ip - r_i) <= z[z_key] + M * (2 - x[(i, j)] - x[(i_prime, j)]),
                    name=f"priority1_{j}_{i}_{i_prime}"
                )

    # 3.4 订单顺序约束
    for j in range(len(machine_list)):
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        for i in valid_i:
            for i_prime in valid_i:
                if i == i_prime:
                    continue
                z_key1 = (j, i, i_prime)
                z_key2 = (j, i_prime, i)
                if z_key1 not in z or z_key2 not in z:
                    continue
                # 两个订单不能同时在同一机器且无顺序关系
                model.addCons(
                    2 * (z[z_key1] + z[z_key2]) <= x[(i, j)] + x[(i_prime, j)],
                    name=f"sequence1_{j}_{i}_{i_prime}"
                )
                model.addCons(
                    x[(i, j)] + x[(i_prime, j)] <= z[z_key1] + z[z_key2] + 1,
                    name=f"sequence2_{j}_{i}_{i_prime}"
                )

    # 3.5 延误时间约束
    for i in range(len(order_list)):
        order = order_list[i]
        # 计算完工时间
        completion_time = scip.quicksum(
            (scip.quicksum(
                order_list[i_prime].production_time * z[(j, i, i_prime)]
                for i_prime in range(len(order_list))
                if i_prime != i and (j, i, i_prime) in z
            ) + x[(i, j)] * machine_list[j].startup_time)  # 机器可用时间
            for j in range(len(machine_list)) if (i, j) in x
        ) + order.production_time  # 加上本订单生产时间

        # 延误时间定义
        model.addCons(completion_time - order.due_time <= delay[i], name=f"delay_lower_{i}")
        model.addCons(delay[i] <= completion_time - order.due_time + M * (1 - u[i]), name=f"delay_upper1_{i}")
        model.addCons(delay[i] <= M * u[i], name=f"delay_upper2_{i}")

    # 3.6 相同优先级订单时间约束
    for j in range(len(machine_list)):
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        # 按优先级分组
        priority_groups = defaultdict(list)
        for i in valid_i:
            priority_groups[order_list[i].priority].append(i)

        for group in priority_groups.values():
            for i in group:
                for i_prime in group:
                    if i == i_prime:
                        continue
                    z_key = (j, i, i_prime)
                    if z_key not in z:
                        continue
                    # 确保时间顺序与z变量一致
                    time_diff_expr = scip.quicksum(
                        (z.get((j, i, s), 0) - z.get((j, i_prime, s), 0)) * order_list[s].production_time
                        for s in valid_i
                    )
                    model.addCons(
                        M * z[z_key] >= time_diff_expr,
                        name=f"time_seq_{j}_{i}_{i_prime}"
                    )

    # 4. 求解模型
    model.optimize()
    status = model.getStatus()
    if status != "optimal":
        logger.warning(f"批次求解未找到最优解，状态: {status}")
        return base_result, base_result["total_cost"]

    # 5. 解析结果并与基础结果合并
    result = deepcopy(base_result)
    current_cost = model.getObjVal()

    # 5.1 合并机器分配
    for i, order in enumerate(order_list):
        for j, machine in enumerate(machine_list):
            if (i, j) in x and model.getVal(x[(i, j)]) > 0.5:
                result["machine_assignment"][order.id] = machine.id

    # 5.2 合并生产序列
    order_map = {o.id: o for o in order_list}
    for j, machine in enumerate(machine_list):
        machine_id = machine.id
        # 获取基础结果中已有的生产序列
        existing_sequence = result["production_sequence"].get(machine_id, [])

        if model.getVal(y[j]) < 0.5:
            continue

        # 计算新订单的生产位置
        new_sequence = []
        for i in range(len(order_list)):
            if model.getVal(x[(i, j)]) < 0.5:
                continue
            # 计算在当前批次中的相对位置
            pos = sum(
                model.getVal(z[(j, i, ip)])
                for ip in range(len(order_list))
                if ip != i and (j, i, ip) in z
            )
            new_sequence.append((order_list[i].id, pos))

        # 排序新订单并合并到已有序列
        new_sequence_sorted = [item[0] for item in sorted(new_sequence, key=lambda x: x[1])]
        result["production_sequence"][machine_id] = existing_sequence + new_sequence_sorted

    # 5.3 合并延误时间
    for i, order in enumerate(order_list):
        result["delay"][order.id] = model.getVal(delay[i])

    # 5.4 更新总成本（基础成本 + 当前批次成本）
    result["total_cost"] = base_result["total_cost"] + current_cost

    model.freeProb()
    return result, current_cost
def solve_normal_orders(
        machines: List[Machine],
        normal_orders: List[Order],
        urgent_result: Dict,
        cij: Dict,
        lambda_param1: float = -1e10,
        lambda_param2: float = 1,
        lambda_param3: float = 1
) -> Tuple[Dict, float]:
    """
    求解正常/固定正常订单的排产模型，修复了z变量未定义的问题
    """
    # 初始化模型
    model = scip.Model("NormalOrderScheduling")

    # 设置参数
    model.setRealParam("limits/memory", 16384)
    model.setBoolParam("misc/allowstrongdualreds", True)
    model.setBoolParam("misc/allowweakdualreds", True)
    model.setRealParam("limits/gap", 0)

    # 预处理
    order_machines = extract_machine_assignments(machines, normal_orders)


    # 机器有效订单列表
    machine_valid_orders = defaultdict(list)
    for order_id, valid_mids in order_machines.items():
        for mid in valid_mids:
            machine_valid_orders[mid].append(order_id)

    # 索引映射
    order_list = normal_orders
    machine_list = machines
    order_idx = {order.id: i for i, order in enumerate(order_list)}
    machine_idx = {machine.id: j for j, machine in enumerate(machine_list)}
    M = 1e10

    # 分离订单类型
    current_fixed_normal = [o for o in normal_orders if o.order_type == "固定正常"]
    current_normal = [o for o in normal_orders if o.order_type == "正常"]
    current_fixed_normal_ids = {o.id for o in current_fixed_normal}

    # 定义决策变量
    # x_ij: 订单i是否由机器j生产
    x = {}
    for i, order in enumerate(order_list):
        order_id = order.id
        valid_machines = order_machines[order_id]
        for j, machine in enumerate(machine_list):
            if machine.id in valid_machines:
                x[(i, j)] = model.addVar(vtype="B", name=f"x_{i}_{j}")
            else:
                x[(i, j)] = model.addVar(vtype="B", name=f"x_{i}_{j}", lb=0, ub=0)

    # 优化z变量定义
    z = {}
    for j in range(len(machine_list)):
        # 获取机器j可生产的订单索引
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        # 仅为i < i'的订单对创建z变量
        for i_idx, i in enumerate(valid_i):
            for i_prime in valid_i[i_idx + 1:]:
                z_key1 = (j, i, i_prime)
                z[z_key1] = model.addVar(vtype="B", name=f"z_{j}_{i}_{i_prime}")
                z_key2 = (j, i_prime, i)
                z[z_key2] = model.addVar(vtype="B", name=f"z_{j}_{i_prime}_{i}")
                model.addCons(z[z_key1] + z[z_key2] <= 1, name=f"z_mutex_{j}_{i}_{i_prime}")

    # 自循环约束
    for j in range(len(machine_list)):
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        for i in valid_i:
            z_key = (j, i, i)
            z[z_key] = model.addVar(vtype="B", name=f"z_{j}_{i}_{i}")
            model.addCons(z[z_key] == 0, name=f"z_self_loop_{j}_{i}")

    # 辅助变量
    y = {j: model.addVar(vtype="B", name=f"y_{j}") for j in range(len(machine_list))}
    u = {i: model.addVar(vtype="B", name=f"u_{i}") for i in range(len(order_list))}
    delay = {i: model.addVar(vtype="C", name=f"delay_{i}", lb=0) for i in range(len(order_list))}

    # 1. 先定义生产开始时间变量（在目标函数之前）
    start_time = {i: model.addVar(vtype="C", name=f"start_time_{i}", lb=0) for i in range(len(order_list))}

    # 2. 再添加开始时间的约束（计算逻辑）
    for i in range(len(order_list)):
        order = order_list[i]
        start_time_expr = scip.quicksum(
            (scip.quicksum(
                order_list[i_prime].production_time * z[(j, i, i_prime)]
                for i_prime in range(len(order_list))
                if i_prime != i and (j, i, i_prime) in z
            ) + x[(i, j)] * machine_list[j].startup_time)
            for j in range(len(machine_list)) if (i, j) in x
        )
        model.addCons(start_time[i] == start_time_expr, name=f"start_time_def_{i}")
    # 目标函数
    startup_cost = lambda_param1 * scip.quicksum(y[j] * machine_list[j].startup_cost for j in range(len(machine_list)))
    production_cost = lambda_param2 * scip.quicksum(
        x[(i, j)] * cij[order_list[i].id][machine_list[j].id]
        for i in range(len(order_list))
        for j in range(len(machine_list))
        if (i, j) in x and machine_list[j].id in order_machines[order_list[i].id]
    )
    # 核心修改：将延误惩罚替换为生产开始时间惩罚（用lambda_param3加权，可结合优先级）
    start_time_penalty = lambda_param3 * scip.quicksum(
        start_time[i] * order_list[i].priority for i in range(len(order_list)))

    model.setObjective(startup_cost + production_cost + start_time_penalty, "minimize")

    # 约束条件
    # 每个订单仅分配给一台有效机器
    for i, order in enumerate(order_list):
        valid_j = [j for j, m in enumerate(machine_list) if m.id in order_machines[order.id]]
        model.addCons(
            scip.quicksum(x[(i, j)] for j in valid_j) == 1,
            name=f"order_assignment_{i}"
        )

    # 机器使用状态关联
    for j in range(len(machine_list)):
        model.addCons(
            y[j] <= scip.quicksum(x[(i, j)] for i in range(len(order_list)) if (i, j) in x),
            name=f"machine_use1_{j}"
        )
        model.addCons(
            scip.quicksum(x[(i, j)] for i in range(len(order_list)) if (i, j) in x) <= M * y[j],
            name=f"machine_use2_{j}"
        )
    # 优先级约束（与文档约束条件匹配）
    for i in range(len(order_list)):
        for i_prime in range(len(order_list)):
            if i == i_prime:
                continue  # 图片中约束针对i≠i'的情况
            # 获取优先级参数（对应图片中的r_i和r_i'）
            r_i = order_list[i].priority
            r_ip = order_list[i_prime].priority

            # 计算∑_{j∈J}(z_{i'i}^j + z_{ii'}^j)
            sum_z = 0
            # 存储存在z[(j, i_prime, i)]和z[(j, i, i_prime)]的机器j
            valid_j = []
            for j in range(len(machine_list)):
                z_key1 = (j, i_prime, i)
                z_key2 = (j, i, i_prime)
                if z_key1 in z and z_key2 in z:
                    sum_z += z[z_key1] + z[z_key2]
                    valid_j.append(j)

            # 对应图片中的约束（5）
            model.addCons(
                M * (sum_z - 1) + scip.quicksum(z[(j, i, i_prime)] for j in valid_j)
                <= max(0, r_ip - r_i + 1),
                name=f"priority_constraint5_{i}_{i_prime}"
            )
            # 对应图片中的约束（6）
            model.addCons(
                min(1, r_ip - r_i)
                <= M * (1 - sum_z) + scip.quicksum(z[(j, i, i_prime)] for j in valid_j),
                name=f"priority_constraint6_{i}_{i_prime}"
            )
    # 正常订单之间的顺序约束（修复：只使用已定义的z变量）
    for j in range(len(machine_list)):
        valid_i = [i for i, order in enumerate(order_list)
                   if machine_list[j].id in order_machines[order.id]]
        for i in valid_i:
            for i_prime in valid_i:
                if i == i_prime:
                    continue
                z_key1 = (j, i, i_prime)
                z_key2 = (j, i_prime, i)
                if z_key1 not in z or z_key2 not in z:
                    continue
                model.addCons(
                    2 * (z[z_key1] + z[z_key2]) <= x[(i, j)] + x[(i_prime, j)],
                    name=f"constraint6_normal_{j}_{i}_{i_prime}"
                )
                model.addCons(
                    x[(i, j)] + x[(i_prime, j)] <= z[z_key1] + z[z_key2] + 1,
                    name=f"constraint7_normal_{j}_{i}_{i_prime}"
                )

    # 约束（7）：同优先级订单时间冲突（M*(1-sum(z_j^{i',i}) + |r_i'-r_i|) ≥ sum(sum(t_s*(z_j^{i,s}-z_j^{i',s})))，∀i≠i'）
    for i in range(len(order_list)):
        for i_prime in range(len(order_list)):
            if i == i_prime:
                continue
            r_i = order_list[i].priority
            r_i_prime = order_list[i_prime].priority
            abs_r_diff = abs(r_i_prime - r_i)  # |r_i' - r_i|
            # 左边：M*(1 - sum(z_j^{i',i})) + |r_i' - r_i|
            left = M * (1 - scip.quicksum(z[(j, i_prime, i)] for j in range(len(machine_list))) + abs_r_diff)
            # 右边：sum_j [ sum_s (t_s * (z_j^{i,s} - z_j^{i',s})) ]
            right = scip.quicksum(
                scip.quicksum(
                    order_list[s].production_time * (z[(j, i, s)] - z[(j, i_prime, s)])
                    for s in range(len(order_list))
                )
                for j in range(len(machine_list))
            )
            model.addCons(left >= right, name=f"same_priority_time_constraint7_{i}_{i_prime}")
    # 求解
    try:
        model.optimize()
        if model.getStatus() != "optimal":
            return urgent_result, urgent_result["total_cost"]
    except Exception as e:
        return urgent_result, urgent_result["total_cost"]

    # 初始化结果字典
    result = {
        "machine_assignment": urgent_result["machine_assignment"].copy(),
        "production_sequence": urgent_result["production_sequence"].copy(),
        "delay": urgent_result["delay"].copy(),
        "total_cost": model.getObjVal() if model.getStatus() == "optimal" else urgent_result["total_cost"],
        "urgent_orders": urgent_result.get("urgent_orders", []),
        "fixed_normal_orders": urgent_result.get("fixed_normal_orders", []) + (
            current_fixed_normal if current_fixed_normal else [])
    }

    # 解析订单分配
    for i, order in enumerate(order_list):
        for j, machine in enumerate(machine_list):
            if (i, j) in x and model.getStatus() == "optimal" and model.getVal(x[(i, j)]) > 0.5:
                result["machine_assignment"][order.id] = machine.id

    # 解析生产序列
    for j, machine in enumerate(machine_list):
        machine_id = machine.id
        if machine_id not in result["production_sequence"]:
            result["production_sequence"][machine_id] = []

        prior_on_machine = result["production_sequence"][machine_id][:]
        prior_count = len(prior_on_machine)
        current_fixed_normal_count = sum(1 for i in range(len(order_list)) if
                                         order_list[i].id in current_fixed_normal_ids and (
                                             i, j) in x and model.getStatus() == "optimal" and model.getVal(
                                             x[(i, j)]) > 0.5)

        current_fixed_normal_on_machine = []
        current_normal_on_machine = []
        for i in range(len(order_list)):
            if (i, j) in x and model.getStatus() == "optimal" and model.getVal(x[(i, j)]) > 0.5:
                # 修复：只使用已定义的z变量计算位置
                pos = sum(model.getVal(z[(j, i, ip)]) for ip in range(len(order_list))
                          if ip != i and (j, i, ip) in z)
                if order_list[i].id in current_fixed_normal_ids:
                    current_fixed_normal_on_machine.append((order_list[i].id, pos + prior_count))
                else:
                    current_normal_on_machine.append((order_list[i].id, pos + prior_count + current_fixed_normal_count))

        result["production_sequence"][machine_id] = prior_on_machine + [
            item[0] for item in sorted(current_fixed_normal_on_machine + current_normal_on_machine, key=lambda x: x[1])
        ]

    # 解析延误
    for i, order in enumerate(order_list):
        if model.getStatus() == "optimal":
            result["delay"][order.id] = model.getVal(delay[i])

    model.freeProb()
    return result, result["total_cost"]
# 定义二次筛选函数
def filter_machines_for_color(
        machines: List[Machine],  # 同一机器类型的机器列表
        color: str,  # 当前订单颜色
        k: int  # 当前颜色的订单数量
) -> List[Machine]:
    """
    对同一机器类型、可生产指定颜色的机器进行二次筛选：
    1. 初始筛选：保留可生产当前颜色（优先级 < HIGH_COST）的机器
    2. 二次筛选：若机器数 > k，按"开始时间"和"颜色优先级"取前k的并集
    """
    # 1. 初始筛选：仅保留可生产当前颜色的机器
    initial_candidates = [
        m for m in machines
        if m.color_priority.get(color, HIGH_COST) < HIGH_COST  # 排除不可生产的机器
    ]
    if not initial_candidates:
        logger.warning(f"机器类型[{machines[0].type}]无可用机器生产颜色[{color}]的订单")
        return []

    # 2. 二次筛选：若机器数 <= k，直接返回；否则按规则筛选
    if len(initial_candidates) <= k:
        return initial_candidates
    # 按"开始时间"升序取前k（越早可用的机器越优先）
    by_start_time = sorted(initial_candidates, key=lambda m: m.startup_time)[:50*k]
    # 按"颜色优先级"升序取前k（优先级数值越小越优先）
    by_priority = sorted(initial_candidates, key=lambda m: m.color_priority[color])[:50*k]

    # 取并集（去重），并按开始时间排序便于后续排产
    selected = list({m.id: m for m in by_start_time + by_priority}.values())
    return sorted(selected, key=lambda m: m.startup_time)
# 按正常订单分类逻辑进行排产
# 按正常订单分类逻辑进行排产（优化版）
def schedule_by_machine_type_and_color(
        machines: List[Machine],
        normal_orders: List[Order],
        prior_result: Dict,
        cij:Dict,
        lambda_params: Tuple[float, float, float] = (-1e10, 100, 0.0001),
        batch_size: int = 1  # 每批最大订单数量
) -> Tuple[Dict, List[Machine]]:
    """
    按机器类型分组，每组内按颜色排序后串行排产，对大额订单分批处理：
    1. 按机器类型分组
    2. 每组内按颜色二次分类
    3. 对颜色排序（按订单数量降序）
    4. 逐颜色排产，订单数量>12时分批处理，每批≤12
    5. 分批排产时按优先级降序，每批完成后更新机器状态
    """
    # 深拷贝机器列表，避免修改原始数据
    machines_copy = deepcopy(machines)
    current_result = deepcopy(prior_result)
    # 1. 按机器类型分组
    machine_type_groups = defaultdict(list)
    for m in machines_copy:
        machine_type_groups[m.type].append(m)

    # 2. 按机器类型处理
    for machine_type, type_machines in machine_type_groups.items():
        logger.info(f"开始处理机器类型[{machine_type}]的正常订单")

        # 2.1 按颜色分类订单（仅当前机器类型的订单）
        color_orders = defaultdict(list)
        for order in normal_orders:
            if order.machine_type != machine_type:
                continue
            # 正常订单颜色为单一列表（如['红色']）
            color = order.color[0] if order.color else "未知颜色"
            color_orders[color].append(order)

        # 2.2 确定颜色排产顺序（按订单数量降序）
        sorted_colors = sorted(
            color_orders.keys(),
            key=lambda c: len(color_orders[c]),
            reverse=True
        )
        logger.info(f"机器类型[{machine_type}]的颜色排产顺序：{sorted_colors}")

        # 2.3 逐颜色排产
        for color in sorted_colors:
            orders = color_orders[color]
            total_orders = len(orders)
            logger.info(f"处理颜色[{color}]的订单，共{total_orders}个")

            # # 2.3.1 二次筛选机器
            # filtered_machines = filter_machines_for_color(type_machines, color, total_orders)
            # logger.info(f"筛选后的机器个数：{len(filtered_machines)}")
            # if not filtered_machines:
            #     logger.error(f"颜色[{color}]无可用机器，跳过该颜色订单")
            #     continue

            # 2.3.2 按优先级排序订单（便于分批处理）
            orders_sorted = sorted(orders, key=lambda x: x.priority, reverse=True)

            # 2.3.3 判断是否需要分批处理
            if total_orders <= batch_size:
                # 订单数量少，直接处理
                sub_result, sub_cost = solve_normal_orders(
                    type_machines,
                    orders_sorted,
                    current_result,
                    cij,
                    lambda_param1=lambda_params[0],
                    lambda_param2=lambda_params[1],
                    lambda_param3=lambda_params[2]
                )
                current_result = sub_result
                update_machines_from_result(type_machines, current_result, orders_sorted)
                update_machine_startup_costs(type_machines, current_result)
                cij = update_cij_by_production_sequence(type_machines, normal_orders, current_result, cij)
                logger.info(f"颜色[{color}]订单处理完成，总成本: {sub_cost:.2f}")
            else:
                # 订单数量多，分批处理
                logger.info(f"颜色[{color}]订单数量超过{batch_size}，开始分批处理")

                # 计算需要的批次数（向上取整）
                num_batches = (total_orders + batch_size - 1) // batch_size
                logger.info(f"共分为{num_batches}批，每批不超过{batch_size}个订单")

                # 分批处理订单
                for batch_idx in range(num_batches):
                    # 计算当前批次的订单范围
                    start_idx = batch_idx * batch_size
                    end_idx = min((batch_idx + 1) * batch_size, total_orders)
                    batch_orders = orders_sorted[start_idx:end_idx]
                    logger.info(f"处理第{batch_idx + 1}/{num_batches}批，订单数量: {len(batch_orders)}")

                    # 求解当前批次的订单排产
                    sub_result, sub_cost = solve_normal_orders(
                        type_machines,
                        batch_orders,
                        current_result,
                        cij,
                        lambda_param1=lambda_params[0],
                        lambda_param2=lambda_params[1],
                        lambda_param3=lambda_params[2]
                    )

                    # 每批处理完成后立即更新结果和机器状态
                    current_result = sub_result
                    # print("⭐⭐", current_result)
                    update_machines_from_result(type_machines, current_result, batch_orders)
                    update_machine_startup_costs(type_machines, current_result)
                    cij = update_cij_by_production_sequence(type_machines, normal_orders, current_result, cij)
                    # print(type_machines)
                    logger.info(f"第{batch_idx + 1}批处理完成，本批成本: {sub_cost:.2f}")

    final_objective = current_result["total_cost"]
    return current_result, final_objective, cij
# 定义更新机器启动时间的函数
def update_machines_from_result(
        machines: List[Machine],
        result: Dict,
        urgent_orders: List[Order]
) -> None:
    """
    根据紧急订单求解结果更新机器的startup_time，为后续订单优化提供准确输入
    严格匹配模型中“机器开始生产时间（${S_j}$）与紧急订单相关”的定义
    :param machines: 机器列表（原地更新，对应模型中的机器集合${J}$）
    :param result: 紧急订单求解函数的输出结果，需包含"production_sequence"键
    :param urgent_orders: 紧急订单列表（用于获取生产时长${t_i}$）
    """
    # 1. 提取生产序列（对应模型中的订单生产顺序约束）
    production_sequence = result.get("production_sequence", {})
    if not production_sequence:
        # print("无紧急订单生产序列，机器startup_time未更新")
        return
    # 2. 构建订单ID到生产时长的映射（对应模型中的${t_i}$）
    order_prod_time = {order.id: order.production_time for order in urgent_orders}
    # 3. 遍历每台机器的生产序列，更新startup_time（对应模型中的${S_j}$）
    for machine_id, order_ids in production_sequence.items():
        # 找到对应的机器对象（匹配机器序号${j}$）
        machine = next((m for m in machines if m.id == machine_id), None)
        if not machine:
            continue
        # 计算处理完所有紧急订单后的可用时间
        current_start_time = machine.startup_time
        # print(current_start_time)# 初始可用时间
        for order_id in order_ids:
            # 按生产序列顺序累加生产时长（符合模型中的顺序约束）
            # debug:print(order_prod_time.get(order_id, 0))
            current_start_time += order_prod_time.get(order_id, 0)
        # 更新机器的启动时间为处理完紧急订单后的时间
        machine.startup_time = current_start_time
        # print(f"机器 {machine_id} 的startup_time已更新为: {current_start_time}")
# 格式化最终排产结果
def format_final_schedule(
        final_result: Dict[str, Any],
        all_orders: List[Order],
        initial_machines: List[Machine]
) -> List[Dict[str, Any]]:
    """
    生成 formatted_list 时，补充 production_time 字段
    """
    logger.debug("开始将求解结果格式化为订单层面的时间表")
    order_map = {o.id: o for o in all_orders}  # 原始订单映射（含 production_time）
    machine_map = {m.id: m for m in initial_machines}
    formatted_list = []
    production_sequences = final_result.get("production_sequence", {})

    for machine_id, order_id_sequence in production_sequences.items():
        if not order_id_sequence:
            continue
        machine = machine_map.get(machine_id)
        if not machine:
            continue
        current_time = machine.startup_time

        for order_id in order_id_sequence:
            order = order_map.get(order_id)
            if not order:
                continue

            start_time = current_time
            end_time = start_time + order.production_time  # 用原始订单的 production_time

            # 关键：添加 production_time 字段到订单字典
            schedule_entry = {
                'order_id': order.id,
                'order_type': order.order_type,
                'machine_id': machine_id,
                'machine_type': order.machine_type,
                'color': order.color,
                'start_time': start_time,
                'end_time': end_time,
                'due_time': order.due_time,
                'priority': order.priority,
                'production_time': order.production_time  # 补充该字段！！！
            }
            formatted_list.append(schedule_entry)
            current_time = end_time

    formatted_list.sort(key=lambda x: int(x['order_id']))
    return formatted_list
# ⭐ --- 新增功能：依据排产结果更新机器开工成本 ---
def update_machine_startup_costs(machines: List[Machine], result: Dict) -> None:
    """
    根据本阶段的排产结果，仅将实际分配了订单的机器的启动成本更新为0。
    未分配订单的机器（即使在production_sequence中用空列表占位）不修改其启动成本。
    """
    production_sequence = result.get("production_sequence", {})
    # 筛选出“实际有订单分配”的机器ID（值为非空列表）
    used_machine_ids = [
        machine_id for machine_id, orders in production_sequence.items()
        if len(orders) > 0  # 仅保留有订单的机器
    ]

    if not used_machine_ids:
        return  # 无已使用机器，不更新

    # 仅更新已使用机器的启动成本
    for machine in machines:
        if machine.id in used_machine_ids:
            machine.startup_cost = 0.0


def full_scheduling_process(machines: List[Machine], orders: List[Order]) -> Tuple[
    List[Dict[str, Any]], Dict[str, Any]]:
    """
    完整的订单排产流程函数，按紧急→固定正常→正常的顺序排产，
    集成优化的紧急订单处理函数，支持批次处理和颜色分组策略
    """
    overall_start = time.time()
    logger.info("=== 开始完整排产流程 ===")

    # 创建机器深拷贝以保留原始状态
    initial_machines = deepcopy(machines)
    current_machines = deepcopy(machines)  # 用于动态更新的机器状态

    # 1. 订单分类与预处理
    classified = classify_orders(orders)
    urgent_orders = classified['urgent']
    fixed_normal_orders = classified['fixed_normal']
    normal_orders = classified['normal']

    # <<< 核心变化 1：在主流程开头，一次性为所有订单创建初始成本矩阵
    logger.info("正在初始化成本矩阵 cij...")
    cij = extract_costs(initial_machines, orders)
    # print("⭐⭐⭐", cij['125873']['1605'])
    logger.info("成本矩阵 cij 初始化完成")

    logger.info(
        f"订单分类完成: 紧急订单 {len(urgent_orders)} 个, 固定正常订单 {len(fixed_normal_orders)} 个, 正常订单 {len(normal_orders)} 个")

    # 2. 排产紧急订单（使用优化的分批处理函数）
    start_urgent = time.time()
    if urgent_orders:
        # 调用优化的紧急订单处理函数
        urgent_result, urgent_obj, updated_cij_after_urgent = solve_urgent_orders_optimized(
            current_machines,
            urgent_orders,
            orders,
            cij,
            lambda_param1=-1e10,
            lambda_param2=100,
            lambda_param3=0.01,
            batch_size=1  # 可根据实际情况调整批次大小
        )
        cij = updated_cij_after_urgent
        # print("⭐⭐⭐", cij['125873']['1605'])
        # 更新机器状态
        update_machines_from_result(current_machines, urgent_result, urgent_orders)
        update_machine_startup_costs(current_machines, urgent_result)

        dur_urgent = time.time() - start_urgent
        logger.info(f"紧急订单排产完成，耗时 {dur_urgent:.2f}s，目标值 = {urgent_obj:.2f}")
    else:
        # 初始化空结果
        urgent_result = {
            "machine_assignment": {},
            "production_sequence": defaultdict(list),
            "delay": {},
            "total_cost": 0.0
        }
        urgent_obj = 0.0
        dur_urgent = 0
        logger.info("无紧急订单需要处理")

    # 3. 排产固定正常订单（基于紧急订单结果）
    start_fixed = time.time()
    if fixed_normal_orders:
        fixed_result, fixed_obj, updated_cij_after_fixed = schedule_by_machine_type_and_color(
            current_machines,
            fixed_normal_orders,
            urgent_result, # 传入紧急订单处理结果作为基础
            cij
        )
        cij = updated_cij_after_fixed
        # print("⭐⭐⭐", cij['125873']['1605'])
        # 更新机器状态
        update_machines_from_result(current_machines, fixed_result, fixed_normal_orders)
        update_machine_startup_costs(current_machines, fixed_result)

        dur_fixed = time.time() - start_fixed
        logger.info(f"固定正常订单排产耗时 {dur_fixed:.2f}s，目标值 = {fixed_obj:.2f}")
    else:
        # 初始化空结果
        fixed_result = deepcopy(urgent_result)
        fixed_obj = 0.0
        dur_fixed = 0
        logger.info("无固定正常订单需要处理")

    # 4. 排产正常订单（基于固定正常订单结果）
    start_normal = time.time()
    if normal_orders:
        # 调用按机器类型和颜色优化的排产函数
        final_result, final_obj , _ = schedule_by_machine_type_and_color(
            current_machines,
            normal_orders,
            fixed_result,  # 基于固定正常订单结果继续排产
            cij
        )

        # 更新机器状态
        update_machines_from_result(current_machines, final_result, normal_orders)

        dur_normal = time.time() - start_normal
        logger.info(f"正常订单排产耗时 {dur_normal:.2f}s，目标值 = {final_obj:.2f}")
    else:
        # 初始化空结果
        final_result = deepcopy(fixed_result)
        final_obj = 0.0
        dur_normal = 0
        logger.info("无正常订单需要处理")

    # 5. 格式化输出结果
    formatted_schedule = format_final_schedule(final_result, orders, initial_machines)
    logger.info("排产结果格式化完成")

    total_elapsed = time.time() - overall_start
    logger.info(f"=== 完整排产流程结束，总耗时 {total_elapsed:.2f}s ===")

    return formatted_schedule, final_result


# 将时间戳转换回时间，精确到天
def _ts_to_date(ts: float) -> str:
    """
    把相对时间戳（秒）转换为 “YYYY‑MM‑DD” 日期字符串。
    参数
    ----
    ts : float
        从 SCHEDULING_START_DATE 起算的秒数（可能带小数）。
    返回
    ----
    str
        形如 2025-07-31 的日期字符串。
    """
    # 注意：ts 可能是浮点数，timedelta 接受 float 秒数是合法的
    dt = SCHEDULING_START_DATE + datetime.timedelta(seconds=ts)
    return dt.strftime('%Y-%m-%d')
# ⭐ --- 新增功能：将秒数格式化为天/小时/分钟/秒 ---
def _format_delay_time(seconds: float) -> str:
    """
    将秒数转换为“XX天XX小时XX分钟XX秒”的格式化字符串。
    如果无延迟，则返回 "无延迟"。
    """
    # 使用一个小的阈值来处理浮点数计算可能带来的微小误差
    if seconds <= 1:
        return "无延迟"

    # 四舍五入到最近的整数秒
    seconds = int(round(seconds))

    # 计算天、小时、分钟、秒
    days, remainder = divmod(seconds, 86400)  # 24 * 3600
    hours, remainder = divmod(remainder, 3600)
    minutes, secs = divmod(remainder, 60)

    return f"{days}天{hours}小时{minutes}分钟{secs}秒"
# ⭐ --- 修改后的打印函数，增加了“延迟时间”列 ---
def _print_schedule_table(schedule: list) -> None:
    rows = []
    for order in schedule:
        # 基于 formatted_list 中调整后的时间计算延迟
        try:
            # 此时 order['start_time']/order['end_time'] 已是假期调整后的值
            end_time_adjusted = float(order['end_time'])
            due_time = float(order['due_time'])
            delay_seconds = max(0, end_time_adjusted - due_time)
        except Exception as e:
            logger.warning(f"订单{order['order_id']}延迟计算失败：{e}")
            delay_seconds = 0

        rows.append({
            'order_id': order['order_id'],
            'machine_id': order['machine_id'],
            'machine_type': order['machine_type'],
            'color': ', '.join(order['color']) if isinstance(order['color'], list) else str(order['color']),
            # 直接使用调整后的时间（转字符串显示）
            'start_date': ts_to_datetime(order['start_time']),  # 调整后开始时间
            'end_date': ts_to_datetime(order['end_time']),  # 调整后结束时间
            'due_date': ts_to_datetime(order['due_time']),
            'order_type': order['order_type'],
            'delayed': "是" if delay_seconds > 1 else "否",
            'delay_time': _format_delay_time(delay_seconds)
        })

    # 表格打印格式（仅显示调整后时间）
    header = (
        f"{'订单ID':<8} | {'机器ID':<10} | {'机器类型':<12} | {'颜色':<12} | "
        f"{'调整后开始时间':<20} | {'调整后结束时间':<20} | {'交期':<20} | "
        f"{'类型':<6} | {'是否延期':<6} | {'延迟时间':<22}"
    )
    line = '-' * len(header)
    print("\n=== 排产结果（全部为假期调整后时间） ===")
    print(line)
    print(header)
    print(line)
    for r in rows:
        print(
            f"{r['order_id']:<8} | {r['machine_id']:<10} | {r['machine_type']:<12} | {r['color']:<12} | "
            f"{r['start_date']:<20} | {r['end_date']:<20} | {r['due_date']:<20} | "
            f"{r['order_type']:<6} | {r['delayed']:<6} | {r['delay_time']:<22}"
        )
    print(line)


def _save_schedule_to_excel(schedule: list, file_name: str, all_orders: List[Order],
                            all_machines: List[Machine]) -> None:
    # 荧光属性映射（原有逻辑不变）
    order_flu_map = {o.id: "是" if o.fluorescence else "否" for o in all_orders}
    machine_flu_map = {m.id: "是" if m.fluorescence else "否" for m in all_machines}

    # 新增：机器停台状态映射（0=不停台，1=停台）
    machine_down_map = {m.id: "是" if m.is_down == 1 else "否" for m in all_machines}

    rows = []
    for order in schedule:
        # 基于调整后的时间计算延迟
        try:
            end_time_adjusted = float(order['end_time'])
            due_time = float(order['due_time'])
            delay_seconds = max(0, end_time_adjusted - due_time)
        except Exception as e:
            logger.warning(f"订单{order['order_id']}延迟计算失败：{e}")
            delay_seconds = 0

        rows.append({
            '订单ID': order['order_id'],
            '订单类型': order['order_type'],
            '优先级': order['priority'],
            '订单荧光属性': order_flu_map.get(order['order_id'], "未知"),
            '机器ID': order['machine_id'],
            '机器类型': order['machine_type'],
            '机器荧光属性': machine_flu_map.get(order['machine_id'], "未知"),
            '机器停台状态': machine_down_map.get(order['machine_id'], "未知"),  # 新增：机器停台状态
            '颜色': ', '.join(order['color']) if isinstance(order['color'], list) else str(order['color']),
            # 保存调整后的时间（明确标注）
            '调整后开始时间': ts_to_datetime(order['start_time']),
            '调整后结束时间': ts_to_datetime(order['end_time']),
            '交期': ts_to_datetime(order['due_time']),
            '是否延期': "是" if delay_seconds > 1 else "否",
            '延迟时间': _format_delay_time(delay_seconds)
        })

    # 保存Excel（原有逻辑不变，仅数据是调整后的值）
    df = pd.DataFrame(rows)
    with pd.ExcelWriter(file_name, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='假期调整后排产结果')
    print(f"调整后的排产结果已保存到：{file_name}")
# 将时间戳转换回时间，精确到秒
def ts_to_datetime(timestamp):
    """
    将数值型时间戳（相对于2025-09-10 00:00:00的秒数）转为字符串格式
    兼容float/int类型的时间戳，避免类型错误
    """
    try:
        # 确保时间戳是数值类型（处理可能的字符串污染）
        timestamp_num = float(timestamp)
        # 调度起点：2025-09-10 00:00:00
        start_datetime = datetime.datetime.combine(
            SCHEDULING_START_DATE,
            datetime.time(0, 0, 0)
        )
        # 计算目标时间
        target_datetime = start_datetime + datetime.timedelta(seconds=timestamp_num)
        # 格式化为字符串（精确到秒）
        return target_datetime.strftime("%Y-%m-%d %H:%M:%S")
    except (ValueError, TypeError) as e:
        logger.warning(f"时间戳转换失败（输入：{timestamp}），返回原始值。错误：{e}")
        return str(timestamp)  # 兜底：返回原始值，避免崩溃
# 3️⃣ 把列表里的时间字段全部转换
def convert_schedule_times(
    schedule: List[Dict],
    *,
    inplace: bool = False
) -> List[Dict]:
    """
    将 schedule 中每条记录的 start_time、end_time、due_time
    从相对秒数转换为 “YYYY‑MM‑DD HH:MM:SS” 字符串。

    参数
    ----
    schedule : List[Dict]
        原始调度基于时间戳的调度结果列表。
    inplace : bool, default False
        若为 True，则直接在原列表上修改；否则返回一个新的列表，原列表保持不变。

    返回
    ----
    List[Dict]
        时间已被转换为字符串的调度列表（如果 inplace=False，则是拷贝）。
    """
    # 是否在原对象上直接改动
    target = schedule if inplace else copy.deepcopy(schedule)

    for item in target:
        # 只要对应键存在，就进行转换
        if "start_time" in item:
            item["start_time"] = ts_to_datetime(item["start_time"])
        if "end_time" in item:
            item["end_time"]   = ts_to_datetime(item["end_time"])
        if "due_time" in item:
            item["due_time"]   = ts_to_datetime(item["due_time"])
    return target
# # 绘制甘特图

def plot_machine_gantt(schedule_data):
    """
    生成机器订单分配的甘特图，优化时间文本显示，避免重叠
    时间文本显示在订单下方，并进行简化和位置调整
    """
    plt.rcParams['axes.unicode_minus'] = False

    machines = sorted(list(set(item['machine_id'] for item in schedule_data)))
    machine_count = len(machines)
    machine_positions = np.arange(machine_count)

    # 为不同订单类型定义颜色
    order_type_colors = {
        '紧急': '#ff4d4d',  # 红色
        '固定紧急': '#cc0000',  # 深红色
        '正常': '#4d79ff',  # 蓝色
        '固定正常': '#4dff88',  # 绿色
        '其他': '#bbbbbb'  # 灰色
    }

    # 创建中文类型到英文图例标签的映射
    order_type_english_labels = {
        '紧急': 'Urgent',
        '固定紧急': 'Fixed Urgent',
        '正常': 'Normal',
        '固定正常': 'Fixed Normal',
        '其他': 'Other'
    }

    # 动态计算图形尺寸：增加高度以容纳下方文本
    fig_height = max(8, 1.2 * machine_count + 3)  # 增加单机器高度占比
    fig, ax = plt.subplots(figsize=(18, fig_height))

    # 记录已使用的文本位置，用于检测重叠
    label_positions = []

    for item in schedule_data:
        start = datetime.datetime.strptime(item['start_time'], "%Y-%m-%d %H:%M:%S")
        end = datetime.datetime.strptime(item['end_time'], "%Y-%m-%d %H:%M:%S")

        # 计算生产时长并简化显示（小时数，保留1位小数）
        duration = end - start
        duration_h = duration.total_seconds() / 3600
        duration_str = f"{duration_h:.1f}h"
        # 简化时间显示格式
        start_str = start.strftime('%m-%d %H:%M')
        end_str = end.strftime('%m-%d %H:%M')

        machine_idx = machines.index(item['machine_id'])
        color = order_type_colors.get(item['order_type'], order_type_colors['其他'])
        # 绘制任务条
        ax.barh(
            y=machine_idx,
            width=mdates.date2num(end) - mdates.date2num(start),
            left=mdates.date2num(start),
            height=0.5,
            color=color,
            edgecolor='black',
            linewidth=0.5
        )
        # 标注订单ID（保持居中）
        mid_time = start + (end - start) / 2
        ax.text(
            mdates.date2num(mid_time),
            machine_idx,
            item['order_id'],
            ha='center',
            va='center',
            fontsize=8,
            color='white',
            fontweight='bold'
        )
        # 动态调整文本位置，避免重叠
        target_y = machine_idx - 0.3  # 初始位置（任务条下方）
        # 检查是否与已有文本重叠，若重叠则向下微调
        while any(abs(target_y - y) < 0.1 for y in label_positions):
            target_y -= 0.2  # 每次下移0.2单位
        # 标注简化后的时间信息（在任务条下方）
        ax.text(
            mdates.date2num(start),  # X坐标对齐任务条起点
            target_y,  # 动态调整后的Y坐标
            f"{start_str}\n{end_str}\n{duration_str}",  # 简化文本内容
            ha='left',
            va='top',
            fontsize=7,
            color='black',
            linespacing=1.2
        )
        # 记录当前文本位置，用于后续重叠检测
        label_positions.append(target_y)
    ax.set_yticks(machine_positions)
    ax.set_yticklabels(machines, fontsize=10)
    ax.set_ylabel('Machine ID', fontsize=12, fontweight='bold')
    ax.set_xlabel('Time', fontsize=12, fontweight='bold')
    # 设置X轴主要刻度定位器为1天间隔
    ax.xaxis.set_major_locator(mdates.DayLocator(interval=1))
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%m-%d %H:%M'))
    fig.autofmt_xdate(rotation=30, ha='right')
    plt.title('Order Machine Allocation Gantt Chart', fontsize=16, fontweight='bold')
    ax.grid(True, which='major', axis='x', linestyle='--', alpha=0.7)
    # 为图例创建元素
    legend_elements = [
        plt.Rectangle(
            (0, 0), 1, 1,
            facecolor=color,
            edgecolor='black',
            label=order_type_english_labels.get(type_name, 'Other')
        )
        for type_name, color in order_type_colors.items() if type_name != '其他'
    ]
    ax.legend(handles=legend_elements, title='Order Type', loc='upper right', bbox_to_anchor=(1.15, 1.02))
    # 调整布局，给下方文本留出空间
    plt.tight_layout(rect=[0, 0.05, 0.9, 1])
    # 检查是否在可以显示GUI的环境中
    if 'DISPLAY' in os.environ or 'QT_QPA_PLATFORM' in os.environ:
        plt.show()
    else:
        # 如果不能，则保存为文件
        save_path = "gantt_chart.png"
        plt.savefig(save_path, bbox_inches='tight')  # 确保所有元素都被保存
        print(f"\n无法显示图形界面，甘特图已保存至: {save_path}")
# def plot_machine_gantt(schedule_data):
#     """
#     生成机器订单分配的甘特图，所有标签使用英文。
#     x轴代表每个机器上的任务顺序，每一行元素紧密堆叠，无间距。
#     """
#     plt.rcParams['axes.unicode_minus'] = False
#
#     # 按机器和开始时间排序数据，确保每个机器上的任务按时间顺序排列
#     schedule_data_sorted = sorted(
#         schedule_data,
#         key=lambda x: (x['machine_id'], datetime.datetime.strptime(x['start_time'], "%Y-%m-%d %H:%M:%S"))
#     )
#
#     machines = sorted(list(set(item['machine_id'] for item in schedule_data_sorted)))
#     machine_count = len(machines)
#     machine_positions = np.arange(machine_count)
#
#     # 为每个机器计算任务顺序和位置
#     machine_tasks = {machine: [] for machine in machines}
#     for item in schedule_data_sorted:
#         machine_tasks[item['machine_id']].append(item)
#
#     # 为不同订单类型定义颜色
#     order_type_colors = {
#         '紧急': '#ff4d4d',  # 红色
#         '固定紧急': '#cc0000',  # 深红色
#         '正常': '#4d79ff',  # 蓝色
#         '固定正常': '#4dff88',  # 绿色
#         '其他': '#bbbbbb'  # 灰色
#     }
#
#     # 中文类型到英文图例标签的映射
#     order_type_english_labels = {
#         '紧急': 'Urgent',
#         '固定紧急': 'Fixed Urgent',
#         '正常': 'Normal',
#         '固定正常': 'Fixed Normal',
#         '其他': 'Other'
#     }
#
#     # 计算每个机器的任务数量，用于确定图表宽度
#     max_tasks_per_machine = max(len(tasks) for tasks in machine_tasks.values()) if machine_tasks else 0
#
#     # 动态计算图形尺寸
#     fig_width = max(10, max_tasks_per_machine * 1.2)  # 基于最多任务数的机器调整宽度
#     fig_height = max(6, 0.8 * machine_count + 2)  # 基于机器数量调整高度
#
#     fig, ax = plt.subplots(figsize=(fig_width, fig_height))
#
#     for machine_idx, machine in enumerate(machines):
#         tasks = machine_tasks[machine]
#         # 每个任务在当前机器的x轴位置：从0开始，依次排列，无间距
#         for task_idx, item in enumerate(tasks):
#             x_position = task_idx  # 位置 = 任务在当前机器中的索引
#             width = 1.0  # 固定宽度为1单位
#
#             color = order_type_colors.get(item['order_type'], order_type_colors['其他'])
#
#             # 绘制甘特图矩形，紧密堆叠
#             ax.barh(
#                 y=machine_idx,
#                 width=width,
#                 left=x_position,
#                 height=0.5,
#                 color=color,
#                 edgecolor='black',
#                 linewidth=0.5
#             )
#
#             # 标注订单ID
#             ax.text(
#                 x_position + width / 2,
#                 machine_idx,
#                 item['order_id'],
#                 ha='center',
#                 va='center',
#                 fontsize=9,
#                 color='white',
#                 fontweight='bold'
#             )
#
#             # 标注开始时间（只显示日期和小时分钟）
#             start_time = datetime.datetime.strptime(item['start_time'], "%Y-%m-%d %H:%M:%S")
#             start_label = start_time.strftime("%m-%d %H:%M")
#             ax.text(
#                 x_position + width / 2,
#                 machine_idx + 0.25,  # 位置在矩形上方
#                 start_label,
#                 ha='center',
#                 va='bottom',
#                 fontsize=7,
#                 color='black'
#             )
#
#     # 设置y轴
#     ax.set_yticks(machine_positions)
#     ax.set_yticklabels(machines, fontsize=10)
#     ax.set_ylabel('Machine ID', fontsize=12, fontweight='bold')
#
#     # 设置x轴（代表每个机器上的任务顺序）
#     ax.set_xlabel('Task Sequence per Machine', fontsize=12, fontweight='bold')
#     ax.set_xlim(0, max_tasks_per_machine)  # x轴范围从0到最大任务数
#     # 合理显示刻度
#     tick_interval = max(1, max_tasks_per_machine // 10) if max_tasks_per_machine > 0 else 1
#     ax.set_xticks(np.arange(0, max_tasks_per_machine + 1, tick_interval))
#     ax.set_xticklabels(np.arange(1, max_tasks_per_machine + 2, tick_interval))  # 1-based索引
#
#     plt.title('Order Machine Allocation Gantt Chart', fontsize=16, fontweight='bold')
#     ax.grid(True, which='major', axis='x', linestyle='--', alpha=0.7)
#
#     # 创建图例
#     legend_elements = [
#         plt.Rectangle(
#             (0, 0), 1, 1,
#             facecolor=color,
#             edgecolor='black',
#             label=order_type_english_labels.get(type_name, 'Other')
#         )
#         for type_name, color in order_type_colors.items() if type_name != '其他'
#     ]
#     ax.legend(handles=legend_elements, title='Order Type', loc='upper right', bbox_to_anchor=(1.15, 1.02))
#
#     plt.tight_layout(rect=[0, 0, 0.9, 1])
#
#     # 检查是否在可以显示GUI的环境中
#     if 'DISPLAY' in os.environ or 'QT_QPA_PLATFORM' in os.environ:
#         plt.show()
#     else:
#         # 如果不能，则保存为文件
#         save_path = "gantt_chart.png"
#         plt.savefig(save_path, dpi=300, bbox_inches='tight')
#         print(f"\n无法显示图形界面，甘特图已保存至: {save_path}")

# --- 更新后的使用示例 ---
# 复用参考函数中的假期合并逻辑，确保输入输出为datetime类型
def merge_holidays(holidays: List[Tuple[datetime.datetime, datetime.datetime]]) -> List[
    Tuple[datetime.datetime, datetime.datetime]]:
    """
    合并重叠或相邻的假期区间，避免重复计算。
    输入：原始假期列表（每个元素为(假期开始datetime, 假期结束datetime)）
    输出：合并后的假期列表（无重叠、按开始时间排序）
    """
    if not holidays:
        return []
    # 按假期开始时间升序排序
    sorted_holidays = sorted(holidays, key=lambda x: x[0])
    merged = [sorted_holidays[0]]

    for curr_start, curr_end in sorted_holidays[1:]:
        last_start, last_end = merged[-1]
        # 若当前假期与上一个假期重叠或相邻，合并为一个区间
        if curr_start <= last_end:
            merged[-1] = (last_start, max(last_end, curr_end))
        else:
            merged.append((curr_start, curr_end))

    logging.info(f"原始假期{len(sorted_holidays)}段，合并后{len(merged)}段")
    return merged


def read_holidays_to_datetime(file_path: str, sheet_name: str = "Holidays") -> List[
    Tuple[datetime.datetime, datetime.datetime]]:
    """
    适配单列「holidays」格式：从Excel读取假期数据（列名是"holidays"，内容如“2025-10-16 20:00 至 2025-10-17 20:00”），
    自动拆分开始/结束时间，转换为datetime区间列表并合并重叠假期。
    """
    holidays = []
    try:
        # 读取假期表（列名是"holidays"，而非之前的"holiday_start"/"holiday_end"）
        holiday_df = pd.read_excel(file_path, sheet_name=sheet_name)
        required_col = "holidays"  # 适配你的Excel实际列名
        if required_col not in holiday_df.columns:
            logging.error(f"假期表缺少必要列！需包含：[{required_col}]，当前列：{list(holiday_df.columns)}")
            return holidays

        # 遍历每一行假期数据，拆分“开始时间”和“结束时间”
        for idx, row in holiday_df.iterrows():
            # 获取单列假期字符串（如“2025-10-16 20:00 至 2025-10-17 20:00”）
            holiday_str = str(row[required_col]).strip()
            if not holiday_str or holiday_str in ["nan", "None"]:
                logging.warning(f"第{idx + 1}行假期数据为空，跳过")
                continue

            # 按“至”字拆分（适配你的数据分隔符）
            if "至" not in holiday_str:
                logging.warning(f"第{idx + 1}行假期格式错误（无“至”分隔）：{holiday_str}，跳过")
                continue
            hol_start_str, hol_end_str = holiday_str.split("至", 1)  # 只拆分第一次出现的“至”
            hol_start_str = hol_start_str.strip()  # 去除前后空格（如“2025-10-16 20:00 ”→ “2025-10-16 20:00”）
            hol_end_str = hol_end_str.strip()

            # 解析拆分后的时间为datetime
            try:
                hol_start = pd.to_datetime(hol_start_str)
                hol_end = pd.to_datetime(hol_end_str)
            except Exception as e:
                logging.warning(
                    f"第{idx + 1}行假期时间解析失败（{hol_start_str}~{hol_end_str}），跳过。错误：{str(e)}")
                continue

            # 过滤无效区间（开始时间≥结束时间）
            if hol_start >= hol_end:
                logging.warning(f"第{idx + 1}行假期区间无效（开始≥结束）：{hol_start}~{hol_end}，跳过")
                continue

            holidays.append((hol_start, hol_end))

        logging.info(f"成功读取{len(holidays)}段原始假期数据（从单列「holidays」拆分）")
    except Exception as e:
        logging.error(f"读取Excel假期表失败：{str(e)}")

    # 合并重叠假期后返回（保持原有逻辑）
    return merge_holidays(holidays)

# def adjust_order_time_with_holidays(
#         formatted_list: List[Dict[str, Any]],
#         machines: List[Machine],
#         merged_holidays: List[Tuple[datetime.datetime, datetime.datetime]]
# ) -> List[Dict[str, Any]]:
#     if not merged_holidays:
#         logging.info("无有效假期数据，无需调整订单时间")
#         return formatted_list
#
#     # 辅助函数：机器时间在假期内→调整为假期结束时间
#     def get_non_holiday_start_time(check_time: datetime.datetime, holidays: List[Tuple[datetime.datetime, datetime.datetime]]) -> datetime.datetime:
#         for hol_start, hol_end in holidays:
#             if hol_start <= check_time <= hol_end:
#                 logging.debug(f"机器时间{check_time.strftime('%Y-%m-%d %H:%M:%S')}在假期内，调整为{hol_end.strftime('%Y-%m-%d %H:%M:%S')}")
#                 return hol_end
#         return check_time
#
#     # 按机器分组
#     machine_orders = defaultdict(list)
#     for order in formatted_list:
#         machine_orders[order["machine_id"]].append(order)
#
#     machine_start_map = {m.id: m.startup_time for m in machines}
#     scheduling_start_dt = datetime.datetime.combine(SCHEDULING_START_DATE, datetime.time.min)
#     adjusted_list = []
#
#     for machine_id, orders in machine_orders.items():
#         logging.info(f"调整机器【{machine_id}】的订单时间（共{len(orders)}个）")
#
#         # 初始化机器可用时间（处理假期穿透）
#         machine_start_sec = machine_start_map.get(machine_id, 0.0)
#         machine_original_dt = scheduling_start_dt + timedelta(seconds=machine_start_sec)
#         current_machine_available_dt = get_non_holiday_start_time(machine_original_dt, merged_holidays)
#
#         for order in orders:
#             order_id = order["order_id"]
#             # 补充生产时长（避免KeyError，若已存在可跳过）
#             try:
#                 original_prod_sec = order["production_time"]
#             except KeyError:
#                 logging.error(f"订单【{order_id}】缺少production_time，跳过调整")
#                 adjusted_list.append(deepcopy(order))
#                 continue
#
#             try:
#                 # -------------------------- 修复核心：开始时间=机器可用时间 --------------------------
#                 order_start_dt = current_machine_available_dt  # 订单开始时间=机器可用时间（非假期）
#                 remaining_work = original_prod_sec
#                 current_time = order_start_dt  # 时间指针从开始时间起步
#                 # -----------------------------------------------------------------------------------
#
#                 # 收集关键时间点（仅订单开始后）
#                 time_points = [current_time]
#                 for hol_start, hol_end in merged_holidays:
#                     time_points.extend([hol_start, hol_end])
#                 valid_time_points = sorted([p for p in list(set(time_points)) if p >= current_time])
#
#                 # 逐区间处理生产（遇假期仅延后结束时间）
#                 for next_point in valid_time_points:
#                     if next_point <= current_time:
#                         continue
#                     interval_sec = (next_point - current_time).total_seconds()
#                     is_holiday = any(hol_start <= current_time and next_point <= hol_end for hol_start, hol_end in merged_holidays)
#
#                     if is_holiday:
#                         current_time = next_point  # 假期：时间跳至结束，工作不推进
#                     else:
#                         work_used = min(remaining_work, interval_sec)
#                         current_time += timedelta(seconds=work_used)
#                         remaining_work -= work_used
#                         if remaining_work <= 0:
#                             break
#
#                 # 处理剩余工作
#                 if remaining_work > 0:
#                     current_time += timedelta(seconds=remaining_work)
#
#                 # -------------------------- 计算最终时间戳（修复后） --------------------------
#                 order_start_sec = (order_start_dt - scheduling_start_dt).total_seconds()  # 开始时间=机器可用时间
#                 order_end_sec = (current_time - scheduling_start_dt).total_seconds()      # 结束时间=含假期的实际时间
#                 # -----------------------------------------------------------------------------------
#
#                 # 保存结果
#                 adjusted_order = deepcopy(order)
#                 adjusted_order["start_time"] = order_start_sec
#                 adjusted_order["end_time"] = order_end_sec
#                 adjusted_order["holiday_elapsed"] = round((current_time - order_start_dt).total_seconds() - original_prod_sec, 2)
#                 adjusted_list.append(adjusted_order)
#
#                 # 更新机器下一个订单的可用时间
#                 current_machine_available_dt = current_time
#                 logging.debug(f"订单【{order_id}】调整完成：开始={order_start_dt.strftime('%Y-%m-%d %H:%M:%S')}，结束={current_time.strftime('%Y-%m-%d %H:%M:%S')}")
#
#             except Exception as e:
#                 logging.warning(f"订单【{order_id}】调整失败，沿用原时间：{str(e)}")
#                 adjusted_list.append(deepcopy(order))
#
#     adjusted_list.sort(key=lambda x: int(x["order_id"]))
#     logging.info(f"所有订单调整完成，共{len(adjusted_list)}个")
#     return adjusted_list
def adjust_order_time_with_holidays(
        formatted_list: List[Dict[str, Any]],
        machines: List[Machine],
        merged_holidays: List[Tuple[dt, dt]],
        # 排序策略参数（默认按priority降序，可灵活修改）
        sort_key: Callable = lambda x: x["priority"],
        reverse: bool = True  # True表示降序（优先级从高到低）
) -> List[Dict[str, Any]]:
    if not merged_holidays:
        logging.info("无有效假期数据，无需调整订单时间")
        return formatted_list

    # 辅助函数：机器时间在假期内→调整为假期结束时间
    def get_non_holiday_start_time(check_time: dt, holidays: List[Tuple[dt, dt]]) -> dt:
        for hol_start, hol_end in holidays:
            if hol_start <= check_time <= hol_end:
                logging.debug(
                    f"机器时间{check_time.strftime('%Y-%m-%d %H:%M:%S')}在假期内，调整为{hol_end.strftime('%Y-%m-%d %H:%M:%S')}")
                return hol_end
        return check_time

    # 1. 按机器分组
    machine_orders = defaultdict(list)
    for order in formatted_list:
        machine_orders[order["machine_id"]].append(order)

    # 2. 对同一机器的订单按指定策略排序（核心：默认按priority降序）
    for machine_id in machine_orders:
        # 按sort_key排序，reverse控制升序/降序
        machine_orders[machine_id].sort(key=sort_key, reverse=reverse)
        logging.debug(
            f"机器【{machine_id}】的订单排序完成，顺序为：{[order['order_id'] for order in machine_orders[machine_id]]}")

    machine_start_map = {m.id: m.startup_time for m in machines}
    scheduling_start_dt = dt.combine(SCHEDULING_START_DATE, datetime.time.min)
    adjusted_list = []

    for machine_id, orders in machine_orders.items():
        logging.info(f"调整机器【{machine_id}】的订单时间（共{len(orders)}个）")

        # 初始化机器可用时间（处理假期穿透）
        machine_start_sec = machine_start_map.get(machine_id, 0.0)
        machine_original_dt = scheduling_start_dt + timedelta(seconds=machine_start_sec)
        current_machine_available_dt = get_non_holiday_start_time(machine_original_dt, merged_holidays)

        for order in orders:
            order_id = order["order_id"]
            # 补充生产时长（避免KeyError）
            try:
                original_prod_sec = order["production_time"]
            except KeyError:
                logging.error(f"订单【{order_id}】缺少production_time，跳过调整")
                adjusted_list.append(copy.deepcopy(order))
                continue

            try:
                # 订单开始时间=机器可用时间（非假期）
                order_start_dt = current_machine_available_dt
                remaining_work = original_prod_sec
                current_time = order_start_dt  # 时间指针从开始时间起步

                # 收集关键时间点（仅订单开始后）
                time_points = [current_time]
                for hol_start, hol_end in merged_holidays:
                    time_points.extend([hol_start, hol_end])
                valid_time_points = sorted([p for p in list(set(time_points)) if p >= current_time])

                # 逐区间处理生产（遇假期仅延后结束时间）
                for next_point in valid_time_points:
                    if next_point <= current_time:
                        continue
                    interval_sec = (next_point - current_time).total_seconds()
                    is_holiday = any(
                        hol_start <= current_time and next_point <= hol_end for hol_start, hol_end in merged_holidays)

                    if is_holiday:
                        current_time = next_point  # 假期：时间跳至结束，工作不推进
                    else:
                        work_used = min(remaining_work, interval_sec)
                        current_time += timedelta(seconds=work_used)
                        remaining_work -= work_used
                        if remaining_work <= 0:
                            break

                # 处理剩余工作
                if remaining_work > 0:
                    current_time += timedelta(seconds=remaining_work)

                # 计算最终时间戳
                order_start_sec = (order_start_dt - scheduling_start_dt).total_seconds()
                order_end_sec = (current_time - scheduling_start_dt).total_seconds()

                # 保存结果
                adjusted_order = copy.deepcopy(order)
                adjusted_order["start_time"] = order_start_sec
                adjusted_order["end_time"] = order_end_sec
                adjusted_order["holiday_elapsed"] = round(
                    (current_time - order_start_dt).total_seconds() - original_prod_sec, 2)
                adjusted_list.append(adjusted_order)

                # 更新机器下一个订单的可用时间
                current_machine_available_dt = current_time
                logging.debug(
                    f"订单【{order_id}】调整完成：开始={order_start_dt.strftime('%Y-%m-%d %H:%M:%S')}，结束={current_time.strftime('%Y-%m-%d %H:%M:%S')}")

            except Exception as e:
                logging.warning(f"订单【{order_id}】调整失败，沿用原时间：{str(e)}")
                adjusted_list.append(copy.deepcopy(order))

    # 按原始订单ID排序（保持整体输出的ID顺序）
    adjusted_list.sort(key=lambda x: int(x["order_id"]))
    logging.info(f"所有订单调整完成，共{len(adjusted_list)}个")
    return adjusted_list
# 最终更新机器时间的函数
def update_machine_startup_time(formatted_list, new_machines):
    """
    根据formatted_list中的订单分配信息更新机器的startup_time

    参数:
        formatted_list: 包含订单信息的列表，每个订单需有'machine_id'、'start_time'、'end_time'字段
        new_machines: 机器对象列表，每个机器需有'id'和'startup_time'属性

    返回:
        更新后的机器列表
    """
    # 1. 按机器ID分组订单，计算每台机器上所有订单的时间差总和
    machine_time_diff = {}
    for order in formatted_list:
        machine_id = order['machine_id']
        # 计算当前订单的end_time与start_time差值（即实际生产耗时）
        time_diff = order['end_time'] - order['start_time']
        # 累加同一机器的时间差
        if machine_id in machine_time_diff:
            machine_time_diff[machine_id] += time_diff
        else:
            machine_time_diff[machine_id] = time_diff

    # 2. 遍历机器列表，更新对应机器的startup_time
    updated_machines = []
    for machine in new_machines:
        # 深拷贝机器对象，避免修改原对象
        updated_machine = machine.__dict__.copy()  # 适用于简单对象，复杂对象建议用copy.deepcopy
        # 转换为Machine对象（假设Machine可通过关键字参数初始化）
        updated_machine = type(machine)(**updated_machine)

        # 检查当前机器是否有对应的订单时间差
        if machine.id in machine_time_diff:
            # 累加时间差到startup_time
            updated_machine.startup_time += machine_time_diff[machine.id]

        updated_machines.append(updated_machine)

    return updated_machines
# 筛选过多订单的机器输出重排订单与机器
def filter_machines_and_orders(formatted_list, threshold_A, orders, machines):
    """
    处理订单列表，筛选出排产数量小于阈值A的机器对象、超出阈值的订单对象，以及剩余的formatted_list

    参数:
        formatted_list: 包含订单信息的列表
        threshold_A: 机器最大排产数量阈值
        orders: Order对象列表，包含所有订单信息
        machines: Machine对象列表，包含所有机器信息

    返回:
        元组，包含三个元素：
            - 排产数量小于阈值A的Machine对象列表
            - 超出阈值的Order对象列表
            - 移除超额订单后的剩余formatted_list列表
    """
    # 1. 统计每个机器的订单数量并分组订单
    machine_counts = {}
    machine_orders = {}
    for order in formatted_list:
        machine_id = order['machine_id']
        # 更新计数
        machine_counts[machine_id] = machine_counts.get(machine_id, 0) + 1
        # 分组订单
        if machine_id not in machine_orders:
            machine_orders[machine_id] = []
        machine_orders[machine_id].append(order)

    # 2. 筛选排产数量小于阈值A的机器ID（注意：原逻辑是< threshold_A，保持不变）
    under_threshold_machine_ids = [
        machine_id for machine_id, count in machine_counts.items()
        if count < threshold_A
    ]

    # 3. 处理超出阈值的机器，提取超出部分的订单ID
    excess_order_ids = []
    over_threshold_machines = [
        machine_id for machine_id, count in machine_counts.items()
        if count > threshold_A
    ]

    for machine_id in over_threshold_machines:
        # 获取该机器的所有订单并按开始时间升序排列
        orders_sorted = sorted(machine_orders[machine_id], key=lambda x: x['start_time'])
        # 计算超出的订单数量并提取ID
        excess_count = len(orders_sorted) - threshold_A
        if excess_count > 0:
            excess = orders_sorted[-excess_count:]  # 取最后excess_count个订单
            excess_order_ids.extend([order['order_id'] for order in excess])

    # 4. 根据ID筛选对应的Machine对象和Order对象
    filtered_machines = [
        machine for machine in machines
        if machine.id in under_threshold_machine_ids
    ]

    filtered_orders = [
        order for order in orders
        if order.id in excess_order_ids
    ]

    # 5. 过滤formatted_list，移除超额订单
    remaining_formatted = [
        order for order in formatted_list
        if order['order_id'] not in excess_order_ids
    ]

    return filtered_machines, filtered_orders, remaining_formatted


from typing import List, Dict, Any
from dataclasses import asdict
def restore_original_order_attributes(final_formatted: List[Dict[str, Any]], original_orders: List[Order]) -> List[
    Dict[str, Any]]:
    """
    将基于虚拟订单的排产结果还原为原始订单的属性，仅保留排产计算出的关键信息

    逻辑：
    1. 保留排产结果中的时间信息（start_time/end_time等）和机器分配信息
    2. 用原始订单的属性覆盖虚拟订单调整过的属性（类型/颜色/荧光等）
    3. 确保每个订单只处理一次（基于order_id匹配）

    参数：
        final_formatted: 基于虚拟订单的最终排产结果列表
        original_orders: 原始订单列表（未经过虚拟调整的）

    返回：
        还原原始属性后的排产结果列表
    """
    # 构建原始订单ID到原始订单的映射，加速查询
    original_order_map = {order.id: order for order in original_orders}
    restored_results = []

    for result in final_formatted:
        order_id = result['order_id']
        original_order = original_order_map.get(order_id)

        if not original_order:
            # 原始订单不存在，保留当前结果并记录警告
            logger.warning(f"排产结果中的订单 '{order_id}' 在原始订单列表中不存在，无法还原属性")
            restored_results.append(result)
            continue

        # 深拷贝当前结果，避免修改原数据
        restored = result.copy()

        # 用原始订单属性覆盖虚拟订单调整过的属性
        original_dict = asdict(original_order)
        # 需要还原的属性列表（根据业务场景调整）
        restore_fields = [
            'order_type', 'machine_type', 'color',
            'priority', 'fluorescence', 'machine_assign'
        ]
        for field in restore_fields:
            if field in original_dict:
                restored[field] = original_dict[field]

        # 特殊处理颜色字段（原始订单可能是多颜色列表）
        restored['color'] = original_order.color

        restored_results.append(restored)

    logger.info(f"完成 {len(restored_results)} 个订单的原始属性还原")
    return restored_results

if __name__ == "__main__":
    try:
        file_path = '20260129.xlsx'
        # 读取初始数据
        machines, orders = process_input_data(file_path)
        print(machines)
        if not machines or not orders:
            raise ValueError("数据读取失败")
        virtual_orders = adjust_fixed_machine_orders(orders, machines)
        # print("🐕🐕🐕", virtual_orders)
        # 初始机器优先级调整
        current_machines = adjust_machine_color_priority(machines)
        # 首次完整排产
        formatted_list, raw_result = full_scheduling_process(current_machines, virtual_orders)
        # print("🐕🐕🐕", formatted_list)
        # 读取假期数据
        merged_holidays = read_holidays_to_datetime(file_path)
        # 首次时间调整（含假期）
        formatted_list = adjust_order_time_with_holidays(formatted_list, current_machines, merged_holidays)

        # 存储所有最终保留的排产结果（初始化为首次排产的结果）
        all_formatted = [formatted_list.copy()]
        # 阈值A（可根据需求调整）
        threshold_A = 10

        # 循环检测并处理超额订单
        while True:
            # 筛选超额订单和可用机器
            filtered_machines, new_orders, updated_formatted = filter_machines_and_orders(
                formatted_list, threshold_A, virtual_orders, current_machines
            )

            # 若没有超额订单，退出循环
            if not new_orders:
                break

            # 更新机器启动时间（基于当前筛选出的机器）
            new_filtered_machines = update_machine_startup_time(formatted_list, filtered_machines)
            # 对超额订单进行二次排产
            formatted_list_1, raw_result_1 = full_scheduling_process(new_filtered_machines, new_orders)
            # 二次排产结果的时间调整（含假期）
            formatted_list_1 = adjust_order_time_with_holidays(formatted_list_1, new_filtered_machines, merged_holidays)

            # 将本次二次排产结果加入总列表
            all_formatted.append(formatted_list_1.copy())
            # 更新下一轮循环的基础排产列表（本轮剩余订单+二次排产订单）
            formatted_list = updated_formatted + formatted_list_1
            # 更新下一轮循环的机器列表（使用本次筛选后的机器）
            current_machines = new_filtered_machines

        # 整合所有循环的排产结果（去重合并，按order_id唯一标识）
        # 用字典去重，确保每个订单只保留最后一次排产结果
        order_dict = {}
        for sub_list in all_formatted:
            for order in sub_list:
                order_dict[order['order_id']] = order  # 后出现的订单会覆盖之前的（最终排产结果）
        virtual_final_formatted_list = list(order_dict.values())
        final_formatted_list = restore_original_order_attributes(virtual_final_formatted_list,orders)
        # print("🐕🐕🐕", final_formatted_list)
        # 结果输出
        print("--- 最终格式化排产计划（循环优化后） ---")
        if not final_formatted_list:
            print("未能生成排产计划。")
        else:
            # 按订单ID排序（可选，方便展示）
            final_formatted_list.sort(key=lambda x: x['order_id'])
            # 打印表格
            _print_schedule_table(final_formatted_list)
            # # 绘制甘特图
            # schedule_for_gantt = convert_schedule_times(final_formatted_list, inplace=False)
            # plot_machine_gantt(schedule_for_gantt)
            # 保存Excel
            _save_schedule_to_excel(final_formatted_list, '0129求解结果.xlsx', orders, machines)

    except Exception as e:
        print(f"\n排产过程出错：{e}")
        logger.error(f"排产出错：{e}", exc_info=True)
