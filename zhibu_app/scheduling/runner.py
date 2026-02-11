from typing import Dict, Any
from .new_model_achieve import restore_original_order_attributes, adjust_fixed_machine_orders, full_scheduling_process, process_input_data, adjust_machine_color_priority, read_holidays_to_datetime, adjust_order_time_with_holidays,update_machine_startup_time,filter_machines_and_orders
from zhibu_app.scheduling.json_to_excel import zhibuaps_json_to_excel
import logging
from datetime import datetime
import traceback
import os
import json
from .new_model_achieve import SCHEDULING_START_DATE
import datetime

def _convert_relative_time(seconds: float) -> str:
    """
    把相对时间（秒，起点是 SCHEDULING_START_DATE）转换为可读字符串
    """
    base_dt = datetime.datetime.combine(SCHEDULING_START_DATE, datetime.time.min)
    dt = base_dt + datetime.timedelta(seconds=seconds)
    return dt.strftime("%Y-%m-%d %H:%M:%S")

logger = logging.getLogger(__name__)

def run_scheduling(json_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    运行调度逻辑，接收 JSON 数据并返回调度结果。
    """
    try:
        # ==== 时间锁检查 ====
        from datetime import datetime
        import sys
        import logging

        logger = logging.getLogger(__name__)

        # ==== 时间锁检查 ====
        EXPIRE_TIME = datetime(2026, 12, 1, 00, 00, 00)  # 过期时间
        if datetime.now() > EXPIRE_TIME:
            logger.error("调度功能已过期，程序终止运行")
            sys.exit(1)  # 直接终止进程

        logger.info("Received JSON input")

        # 提前验证 JSON 数据结构
        if not isinstance(json_data, dict):
            raise TypeError("JSON 输入必须是字典")
        if "WeavingProductPlan" not in json_data:
            raise KeyError("缺少 WeavingProductPlan 字段")
        if not isinstance(json_data["WeavingProductPlan"], list) or not json_data["WeavingProductPlan"]:
            raise ValueError("WeavingProductPlan 必须是非空列表")
        if "SchedulingRule" not in json_data["WeavingProductPlan"][0]:
            raise KeyError("缺少 SchedulingRule 字段")
        if "ProductPlace" not in json_data["WeavingProductPlan"][0]:
            raise KeyError("缺少 ProductPlace 字段")
        if "Order" not in json_data["WeavingProductPlan"][0]:
            raise KeyError("缺少 Order 字段")
        if "Facility" not in json_data["WeavingProductPlan"][0]:
            raise KeyError("缺少 Facility 字段")

        # ==== 1. 保存 JSON 到当前目录临时文件 ====
        json_file_path = os.path.join(os.getcwd(), "tmp_input.json")
        with open(json_file_path, "w", encoding="utf-8") as f:
            json.dump(json_data, f, ensure_ascii=False, indent=2)

        # ==== 2. JSON → Excel ====
        try:
            zhibuaps_json_to_excel(
                json_file=json_file_path,
                output_dir=os.getcwd(),
                output_name="100"
            )
            excel_file_path = "100.xlsx"
        except Exception as e:
            logger.error(f"JSON 转 Excel 失败: {str(e)}\n{traceback.format_exc()}")
            raise ValueError(f"JSON 转 Excel 失败: {str(e)}")

        # ==== 3. Excel → machines, orders ====
        machines, orders = process_input_data(excel_file_path)
        virtual_orders = adjust_fixed_machine_orders(orders, machines)
        if not machines or not orders:
            raise ValueError("数据读取失败")
        logger.info(f"Parsed {len(orders)} orders, {len(machines)} machines")

        # ==== 4. 调用调度模型 ====
        try:
            # 初始机器优先级调整
            current_machines = adjust_machine_color_priority(machines)
            # 首次完整排产
            formatted_list, raw_result = full_scheduling_process(current_machines, virtual_orders)
            # 读取假期数据
            merged_holidays = read_holidays_to_datetime(excel_file_path)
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
                formatted_list_1 = adjust_order_time_with_holidays(formatted_list_1, new_filtered_machines,
                                                                   merged_holidays)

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
            final_formatted_list = restore_original_order_attributes(virtual_final_formatted_list, orders)

        except Exception as e:
            logger.error(f"调度模型解析失败: {str(e)}\n{traceback.format_exc()}")
            raise ValueError(f"调度模型解析失败: {str(e)}")

        # ==== 5. 转换时间戳 → 可读时间 ====
        for item in final_formatted_list:
            try:
                item["start_time"] = _convert_relative_time(item["start_time"])
                item["end_time"] = _convert_relative_time(item["end_time"])
                item["due_time"] = _convert_relative_time(item["due_time"])
            except (TypeError, ValueError) as e:
                raise ValueError(f"时间转换失败: {str(e)}")
        # ==== 6. 根据 order_id 补充 ProductionNo / WeavingProcessNO ====
        order_list = json_data["WeavingProductPlan"][0]["Order"]["OrderList"]
        entry_map = {str(o["EntryId"]): o for o in order_list}

        for item in final_formatted_list:
            order_data = entry_map.get(str(item["order_id"]))
            if not order_data:
                logger.warning(f"未找到订单信息: order_id={item['order_id']}")
                item["ProductionNo"] = ""
                item["WeavingProcessNO"] = ""
                continue

            item["ProductionNo"] = order_data.get("ProductionNo", "")
            item["WeavingProcessNO"] = order_data.get("WeavingProcessNO", "")

        logger.info(f"Generated schedule with {len(final_formatted_list)} assignments")
        print("--------------------------------")
        print(final_formatted_list)
        print("--------------------------------")

        # ==== 6. 保持原有 Result 拼接逻辑 ====
        order_list = json_data["WeavingProductPlan"][0]["Order"]["OrderList"]
        product_place = json_data["WeavingProductPlan"][0]["ProductPlace"]
        factory_obj = product_place["WorkShopObj"]

        if not order_list:
            raise ValueError("OrderList 为空")
        for order in order_list:
            if "EntryId" not in order or "FabricNoObj" not in order or "DetailObj" not in order:
                raise KeyError(f"订单缺少必要字段: EntryId, FabricNoObj 或 DetailObj")

        entry_map = {str(order["EntryId"]): order for order in order_list}

        entry_objs = []
        for sched in final_formatted_list:
            order_data = entry_map.get(str(sched["order_id"]))
            if not order_data:
                logger.warning(f"未找到订单: order_id={sched['order_id']}")
                continue

            if not isinstance(order_data.get("FabricNoObj"), dict) or not order_data["FabricNoObj"].get("Id"):
                raise KeyError(f"订单 {order_data['EntryId']} 的 FabricNoObj 无效")
            if not isinstance(order_data.get("DetailObj"), list) or not order_data["DetailObj"]:
                raise KeyError(f"订单 {order_data['EntryId']} 的 DetailObj 为空")

            entry_objs.append({
                "EntryId": order_data["EntryId"],
                "WeavingProcessNO": order_data.get("WeavingProcessNO", ""),
                "ProductionNo": order_data.get("ProductionNo", ""),
                "FabricNo": {
                    "Id": order_data["FabricNoObj"]["Id"],
                    "Number": order_data["FabricNoObj"]["Number"],
                    "Name": order_data["FabricNoObj"]["Name"]
                },
                "IsCutAxis": order_data.get("IsCutAxis", "0"),
                "DoffNum": order_data.get("DoffNum", 0),
                "StartTime": sched["start_time"],
                "EndTime": sched["end_time"],
                "DetailObj": [
                    {
                        "DetailId": order_data["DetailObj"][0]["DetailId"],
                        "WorkCenterObj": {
                            "Sno": order_data["DetailObj"][0]["WorkCenterObj"]["Sno"],
                            "Id": order_data["DetailObj"][0]["WorkCenterObj"]["Id"],
                            "Number": order_data["DetailObj"][0]["WorkCenterObj"]["Number"],
                            "Name": order_data["DetailObj"][0]["WorkCenterObj"]["Name"],
                            "StartTime": sched["start_time"],
                            "EndTime": sched["end_time"],
                            "MachineNO": str(sched["machine_id"])
                        }
                    }
                ],
                "MachineNO": str(sched["machine_id"])
            })

        return {
            "Flag": "1",
            "Message": "Success",
            "Result": [{
                "FactoryObj": {
                    "Id": factory_obj["Id"],
                    "Number": factory_obj["Number"],
                    "Name": factory_obj["Name"]
                },
                "EntryObj": entry_objs
            }],
            "http_status": 200
        }

    except Exception as e:
        # 保留原有异常处理
        logger.error(f"意外服务器错误: {str(e)}\n{traceback.format_exc()}")
        return {
            "Flag": "0",
            "Message": {
                "Type": str(type(e)).split("'")[1],
                "Value": f"意外调度错误: {str(e)}"
            },
            "Result": {},
            "http_status": 500
        }

    finally:
        # ==== 7. 清理临时文件 ====
        for fpath in [json_file_path, excel_file_path]:
            if fpath and os.path.exists(fpath):
                try:
                    os.remove(fpath)
                    logger.info(f"已删除临时文件: {fpath}")
                except Exception as cleanup_err:
                    logger.warning(f"删除临时文件失败 {fpath}: {cleanup_err}")