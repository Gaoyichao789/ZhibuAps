import pandas as pd
import json
import os
import logging
from datetime import datetime, date, timedelta
from zhibu_app.scheduling.new_model_achieve import Machine, Order, CalendarDay, SCHEDULING_START_DATE
from typing import Dict, Any, List, Tuple
from collections import defaultdict

# 配置日志
logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

def zhibuaps_json_to_excel(
    json_file: str = "D:/织布接口集合/ZhibuAps/20251114.json",
    output_dir: str = "D:/织布接口集合/ZhibuAps",
    output_name: str = None
) -> str:
    """
    将 ZhibuAps JSON 文件转换为 Excel 表，生成 Machine、Order 和 Calendar 三个 Sheet。
    - Machine Sheet：机器信息
    - Order Sheet：订单信息
    - Calendar Sheet：只显示休假时间段（holiday_start, holiday_end）
    """
    try:
        if not os.path.exists(json_file):
            logger.error("JSON 文件不存在: %s", json_file)
            raise FileNotFoundError(f"JSON 文件不存在: {json_file}")

        with open(json_file, 'rb') as f:
            data = f.read()
            try:
                json_data = json.loads(data.decode('utf-8'))
            except UnicodeDecodeError:
                json_data = json.loads(data.decode('gbk', errors='ignore'))
        logger.info("成功读取 JSON 文件: %s", json_file)

        os.makedirs(output_dir, exist_ok=True)
        # ✅ 文件名逻辑修改开始
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if output_name:
            # 如果用户传了文件名
            if not output_name.lower().endswith(".xlsx"):
                output_name += ".xlsx"
            output_file = os.path.join(output_dir, output_name)
        else:
            # 否则自动带时间戳
            output_file = os.path.join(output_dir, f"zhibuaps_scheduling_data_{timestamp}.xlsx")
        # ✅ 文件名逻辑修改结束

        # 接收 calendar_days
        orders, machines, time_slots, reference_date, calendar_days = extract_orders_and_machines(json_data)

        # ============ Machine ============
        machine_list = []
        for machine in machines:
            if machine.fluorescence == "有荧光":
                fluorescence = "是"
            elif machine.fluorescence == "无荧光":
                fluorescence = "否"
            else:
                fluorescence = "否"
                logger.warning(f"机器 {machine.id} 的 fluorescence 无效: {machine.fluorescence}，使用默认值 '否'")
            machine_dict = {
                "id": machine.id,
                "type": machine.type,
                "startup_cost": machine.startup_cost,
                "color_priority": ",".join(
                    [f"{color}:{priority}" for color, priority in machine.color_priority.items()]),
                "startup_time": datetime.fromtimestamp(machine.startup_time).strftime(
                    "%Y-%m-%d %H:%M:%S") if machine.startup_time else "",
                "fluorescence": fluorescence
            }
            machine_list.append(machine_dict)

        # ============ Order ============
        order_list = []
        for order in orders:
            if order.fluorescence == "有荧光":
                fluorescence = "是"
            elif order.fluorescence == "无荧光":
                fluorescence = "否"
            else:
                fluorescence = "否"
                logger.warning(f"订单 {order.id} 的 fluorescence 无效: {order.fluorescence}，使用默认值 '否'")
            order_dict = {
                "id": order.id,
                "due_time": datetime.fromtimestamp(order.due_time).strftime("%Y-%m-%d") if order.due_time else "",
                "machine_type": order.machine_type,
                "color": order.color if isinstance(order.color, str) else ",".join(order.color),
                "priority": order.priority,
                "production_time": order.production_time,
                "order_type": order.order_type,
                "machine_assign": order.machine_assign or "",
                "fluorescence": fluorescence
            }
            order_list.append(order_dict)

        # ============ Calendar (休假区间，带时分秒) ============
        holiday_list = []
        holidays = sorted([cal.date for cal in calendar_days if not cal.is_working])

        if holidays:
            start = holidays[0]
            end = holidays[0]
            for d in holidays[1:]:
                if (d - end).days == 1:
                    # 连续休假
                    end = d
                else:
                    # 保存前一个假期区间
                    start_time = (start - timedelta(days=1)).strftime("%Y-%m-%d 20:00")
                    end_time = end.strftime("%Y-%m-%d 20:00")
                    holiday_list.append(f"{start_time} 至 {end_time}")
                    start = d
                    end = d

            # 保存最后一个区间
            start_time = (start - timedelta(days=1)).strftime("%Y-%m-%d 20:00")
            end_time = end.strftime("%Y-%m-%d 20:00")
            holiday_list.append(f"{start_time} 至 {end_time}")

        # 生成 DataFrame（带列名）
        calendar_df = pd.DataFrame(holiday_list, columns=["holidays"])
        logger.info(f"解析假期区间数量: {len(holiday_list)}")

        # ============ 保存 Excel ============
        machine_df = pd.DataFrame(machine_list)
        order_df = pd.DataFrame(order_list)

        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            machine_df.to_excel(writer, sheet_name="Machine", index=False)
            order_df.to_excel(writer, sheet_name="Order", index=False)
            calendar_df.to_excel(writer, sheet_name="Holidays", index=False)

        logger.info("JSON 数据已保存为 Excel: %s", output_file)
        return output_file

    except json.JSONDecodeError as e:
        logger.error("JSON 解析失败: %s", repr(e))
        raise ValueError(f"JSON 解析失败: {e}")
    except Exception as e:
        logger.error("处理 JSON 到 Excel 失败: %s", repr(e))
        raise

def extract_orders_and_machines(json_data: Dict[str, Any]) -> Tuple[List[Any], List[Any], int, date, List[CalendarDay]]:
    """
    从 JSON 输入解析订单、机器、时间槽和参考日期，映射到 Machine 和 Order 类。
    确保 FacilityObj 优先级跨 EntryObj 递增，IfDeadline="是" 时跳到下一个 WeavingExpandObj。
    新逻辑：按原 FacPriority 分组后，按机器开机时间（timestamp）升序排序，重新赋予优先级。
    """
    try:
        orders = []
        machines = []
        machine_types = set()
        reference_date = date(2025, 7, 1)

        if not json_data.get("WeavingProductPlan"):
            logger.error("JSON 中缺少 WeavingProductPlan")
            raise ValueError("JSON 中缺少 WeavingProductPlan")

        # 先收集所有机器的信息，包括 startup_time (timestamp)
        machine_info = {}  # fac_name -> {"type": str, "startup_time": float, "fluorescence": str}
        for plan in json_data.get("WeavingProductPlan", []):
            factory = plan.get("Facility", {}).get("FactoryObj", {})
            resource_obj = factory.get("ResourceObj", [])
            facility_objs = []
            if isinstance(resource_obj, list):
                for res_idx, res in enumerate(resource_obj):
                    if isinstance(res, dict):
                        facility_objs.extend(res.get("FacilityObj", []))
                        logger.debug("ResourceObj[%d] FacilityObj 数量: %d", res_idx, len(res.get("FacilityObj", [])))
                    else:
                        logger.warning("ResourceObj[%d] 不是字典: %s", res_idx, type(res))
            else:
                logger.warning("ResourceObj 格式无效: %s", type(resource_obj))

            for facility in facility_objs:
                machine_id = facility.get("FacName", "")
                if not machine_id:
                    logger.warning("FacilityObj 缺少 FacName，跳过")
                    continue

                down_state = str(facility.get("DownState", "0")).strip()
                if down_state == "1":
                    logger.info(f"机器 {machine_id} DownState=1（停机），跳过此机器")
                    continue

                if machine_id in machine_info:
                    continue  # 避免重复

                machine_type = facility.get("WeavingFacType", "")
                if not machine_type:
                    logger.error(f"机器 {machine_id} 缺少 WeavingFacType")
                    raise ValueError(f"机器 {machine_id} 缺少 WeavingFacType")

                machine_startup = facility.get("ExpectedEndTime", "")
                if not machine_startup:
                    logger.error(f"机器 {machine_id} 缺少 ExpectedEndTime")
                    raise ValueError(f"机器 {machine_id} 缺少 ExpectedEndTime")
                try:
                    parsed_date = datetime.strptime(machine_startup, "%Y-%m-%d %H:%M:%S")
                except ValueError:
                    logger.error(f"机器 {machine_id} 的 ExpectedEndTime 格式错误: {machine_startup}")
                    raise
                now = datetime.now()
                final_time = max(parsed_date, now)
                timestamp = final_time.timestamp()
                logger.info(f"机器 {machine_id} 最终启动时间: {final_time.strftime('%Y-%m-%d %H:%M:%S')}")

                fluorescence = facility.get("IfFlsore", "无荧光")

                machine_info[machine_id] = {
                    "type": machine_type,
                    "startup_time": timestamp,
                    "fluorescence": fluorescence
                }

        # 构建 color_to_facility，使用原 FacPriority
        DEFAULT_PRIORITY = 999
        color_to_facility = {}
        for plan in json_data.get("WeavingProductPlan", []):
            scheduling_rule = plan.get("SchedulingRule", {})
            for expand in scheduling_rule.get("WeavingExpandObj", []):
                fabric_color = expand.get("FabricColor")
                weaving_fac_type = expand.get("WeavingFacType")
                if not fabric_color or not weaving_fac_type:
                    logger.warning("WeavingExpandObj 缺少 FabricColor 或 WeavingFacType，跳过")
                    continue
                key = (fabric_color, weaving_fac_type)
                if key not in color_to_facility:
                    color_to_facility[key] = []
                    seen = set()
                else:
                    seen = {f["FacName"] for f in color_to_facility[key]}
                skip_expand = False

                for entry_idx, entry in enumerate(expand.get("EntryObj", [])):
                    if skip_expand:
                        break
                    facility_objs = entry.get("FacColorObj", {}).get("FacilityObj", [])
                    if_reverse = entry.get("IfReverse", False)
                    if not isinstance(if_reverse, bool):
                        logger.warning(f"无效 IfReverse 值: {if_reverse}，使用默认值 False")
                        if_reverse = False

                    sorted_facilities = sorted(
                        facility_objs,
                        key=lambda x: x.get("FacPriority", DEFAULT_PRIORITY),
                        reverse=if_reverse
                    )
                    logger.debug(
                        f"处理 EntryObj[{entry_idx}]，IfReverse={if_reverse}，排序后 FacilityObj: {[f['FacName'] for f in sorted_facilities]}")
                    for f in sorted_facilities:
                        fac_name = f.get("FacName")
                        orig_priority = f.get("FacPriority", DEFAULT_PRIORITY)
                        if_deadline = f.get("IfDeadline", "否")
                        if not fac_name:
                            logger.warning("FacilityObj 缺少 FacName，跳过")
                            continue
                        if if_deadline not in ["是", "否"]:
                            logger.warning(f"无效 IfDeadline 值: {if_deadline} 于 FacName={fac_name}，视为 '否'")
                            if_deadline = "否"
                        if if_deadline == "是":
                            logger.info(f"遇到 IfDeadline='是' 于 FacName={fac_name}")
                            if if_reverse:
                                # IfReverse: true, 添加当前 FacName 后跳出
                                if fac_name not in seen:
                                    color_to_facility[key].append({
                                        "FacName": fac_name,
                                        "FacPriority": orig_priority
                                    })
                                    seen.add(fac_name)
                                    logger.debug(
                                        f"IfReverse=true, 添加 IfDeadline='是' 的 FacName={fac_name} 到 {key}，优先级={orig_priority}")
                                logger.info(f"IfReverse=true, 终止处理当前 EntryObj 并跳到下一个 WeavingExpandObj")
                                skip_expand = True
                                break
                            else:
                                # IfReverse: false, 直接跳出当前 EntryObj
                                skip_expand = True
                                logger.info(f"IfReverse=false, 终止处理当前 EntryObj")
                                break
                        if fac_name not in seen:
                            color_to_facility[key].append({
                                "FacName": fac_name,
                                "FacPriority": orig_priority
                            })
                            seen.add(fac_name)
                            logger.debug(f"添加 FacName={fac_name} 到 {key}，优先级={orig_priority}")

                if key in color_to_facility:
                    color_to_facility[key].sort(key=lambda x: x["FacPriority"])
                    logger.debug(f"完成 WeavingExpandObj for {key}（初始排序后）: {color_to_facility[key]}")

        # 新处理：对于每个 key (颜色, 机型)，按原 FacPriority 分组，然后按组内机器的开机时间（timestamp 升序）排序，重新赋予连续优先级
        for key in color_to_facility:
            groups = defaultdict(list)
            for f in color_to_facility[key]:
                orig_p = f["FacPriority"]
                groups[orig_p].append(f)

            new_list = []
            new_priority = 1.0  # 从 1.0 开始递增

            for orig_p in sorted(groups):  # 按原优先级从小到大处理组
                group = groups[orig_p]
                # 按机器 startup_time 升序排序（最早开机时间先，即小 timestamp 先）
                sorted_group = sorted(
                    group,
                    key=lambda x: machine_info.get(x["FacName"], {"startup_time": float('inf')})["startup_time"]
                )
                for f in sorted_group:
                    f["FacPriority"] = new_priority
                    new_list.append(f)
                    new_priority += 1.0

            # 更新 color_to_facility[key] 为新列表（已按新优先级排序）
            new_list.sort(key=lambda x: x["FacPriority"])
            color_to_facility[key] = new_list
            logger.debug(f"完成 {key} 的优先级重新赋值和排序（按开机时间升序）: {color_to_facility[key]}")

        logger.info(f"整合 FacilityObj 映射（优先级重新赋值后）: {color_to_facility}")

        # 构建 machines
        machine_ids = set()
        for machine_id, info in machine_info.items():
            if machine_id in machine_ids:
                continue
            machine_ids.add(machine_id)

            machine_type = info["type"]
            machine_types.add(machine_type)

            color_priority = {}
            found = False
            for (fabric_color, fac_type), facilities in color_to_facility.items():
                if fac_type != machine_type:
                    continue
                for f in facilities:
                    if f.get("FacName") == machine_id:
                        color_priority[fabric_color] = f.get("FacPriority")
                        found = True
            if not found:
                color_priority = {}
                logger.info(f"机器 {machine_id} (机型={machine_type}) 未在 FacilityObj 中找到匹配")

            machine = Machine(
                id=machine_id,
                type=machine_type,
                startup_cost=5.0,
                color_priority=color_priority,
                startup_time=info["startup_time"],
                fluorescence=info["fluorescence"]
            )
            machines.append(machine)
            logger.info(f"机器 {machine_id} color_priority: {color_priority}, fluorescence: {info['fluorescence']}")

        # 构建 orders
        for plan in json_data.get("WeavingProductPlan", []):
            order_data = plan.get("Order", {})
            if not order_data.get("OrderList"):
                logger.warning("WeavingProductPlan 中缺少 OrderList")
                continue
            for order_item in order_data.get("OrderList", []):
                order_id = str(order_item.get("EntryId", ""))
                if not order_id:
                    logger.warning("订单缺少 EntryId，跳过")
                    continue

                machine_type = order_item.get("WeavingFacType", "")
                if not machine_type:
                    logger.error(f"订单 {order_id} 缺少 WeavingFacType")
                    raise ValueError(f"订单 {order_id} 缺少 WeavingFacType")

                order_type = (order_item.get("OrderState", "") or "")[:-2]

                # color = []
                # if order_type == "紧急":
                #     try:
                #         l_value = float(order_item.get("FabricColorLValue", 0))
                #     except (TypeError, ValueError):
                #         logger.warning(f"订单 {order_id} 的 FabricColorLValue 无效，跳过颜色匹配")
                #         l_value = None
                #     if l_value is not None:
                #         color_value_obj = plan.get("SchedulingRule", {}).get("WeavingColorValueObj", {})
                #         for obj in color_value_obj:
                #             for entry in obj.get("EntryObj", []):
                #                 try:
                #                     lower = float(entry.get("LowerLimit", float('-inf')))
                #                     upper = float(entry.get("UpperLimit", float('inf')))
                #                     if lower <= l_value <= upper:
                #                         matched_color = entry.get("ColorOne", "")
                #                         if matched_color:
                #                             color.append(matched_color)
                #                 except (TypeError, ValueError):
                #                     logger.warning(f"订单 {order_id} 的颜色区间无效: {entry}")
                #     if not color:
                #         logger.warning(f"订单 {order_id} 的 L值 {l_value} 未匹配到任何颜色，color 为空列表")
                # else:
                #     fabric_color = order_item.get("FabricColor", "")
                #     if fabric_color:
                #         color = [fabric_color]
                #     else:
                #         color = []
                fabric_color = order_item.get("FabricColor", "")
                if fabric_color:
                    color = [fabric_color]
                else:
                    color = []

                plan_stop_day = order_item.get("PlanStopDay", "2025-08-15")
                try:
                    timestamp = datetime.strptime(plan_stop_day, "%Y-%m-%d")
                    due_date = timestamp.timestamp()
                except (TypeError, ValueError):
                    logger.error(f"订单 {order_id} 的 PlanStopDay 格式无效: {plan_stop_day}")
                    raise ValueError(f"订单 {order_id} 的 PlanStopDay 格式无效: {plan_stop_day}")

                weave_time_hours = float(order_item.get("WeaveTime", 200.0))
                if weave_time_hours <= 0:
                    logger.warning(f"订单 {order_id} 的 WeaveTime 无效({weave_time_hours} 小时)，已使用默认值 200 小时")
                    weave_time_hours = 200.0
                weave_time = weave_time_hours * 60 * 60

                priority = order_item.get("Priority")
                if priority is None or not isinstance(priority, (int, float)) or priority <= 0:
                    logger.warning(f"订单 {order_id} 的 Priority 无效或缺失: {priority}，使用默认值 3.0")
                    priority = 3.0
                else:
                    try:
                        priority = float(priority)
                    except (TypeError, ValueError):
                        logger.warning(f"订单 {order_id} 的 Priority 格式无效: {priority}，使用默认值 3.0")
                        priority = 3.0

                machine_assign = order_item.get("MachineNO") or "all"

                fluorescence = order_item.get("IfFlsore", "无荧光")
                order = Order(
                    id=order_id,
                    due_time=due_date,
                    machine_type=machine_type,
                    color=color,
                    priority=priority,
                    production_time=weave_time,
                    order_type=order_type,
                    machine_assign=machine_assign,
                    fluorescence=fluorescence
                )
                orders.append(order)
                logger.info(
                    f"订单 {order_id}: machine_type={machine_type}, due_time={due_date}, priority={priority}, production_time={weave_time}秒, order_type={order.order_type}, machine_assign={order.machine_assign}, fluorescence={fluorescence}")

        time_slots = int(json_data.get("time_slots", 0)) * 24 * 3600 if json_data.get("time_slots") else 0
        logger.info(f"解析时间槽: {time_slots}秒")

        calendar_days: List[CalendarDay] = []
        for plan in json_data.get("WeavingProductPlan", []):
            calendar = plan.get("Calendar", {})
            for entry in calendar.get("CalendarObj", []):
                day_str = entry.get("Date")
                prod_flag = entry.get("Productiondate", "否")
                try:
                    d = datetime.strptime(day_str, "%Y-%m-%d").date()
                except Exception:
                    logger.warning(f"无效日期格式: {day_str}")
                    continue
                is_working = True if prod_flag in ["是", "1", 1] else False
                calendar_days.append(CalendarDay(date=d, is_working=is_working))
        logger.info(f"解析 Calendar 天数: {len(calendar_days)}")

        return orders, machines, time_slots, reference_date, calendar_days

    except KeyError as e:
        logger.error(f"JSON 中缺少必需字段: {e}")
        raise ValueError(f"JSON 中缺少必需字段: {e}")
    except (TypeError, ValueError) as e:
        logger.error(f"无效的 JSON 数据格式: {e}")
        raise ValueError(f"无效的 JSON 数据格式: {e}")

def main():
    """
    主函数，运行 JSON 到 Excel 转换。
    """
    try:
        output_file = zhibuaps_json_to_excel()
        print(f"Excel 文件已生成: {output_file}")
    except Exception as e:
        print(f"错误: {repr(e)}")

if __name__ == "__main__":
    main()