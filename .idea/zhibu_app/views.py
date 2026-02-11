from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt
import json
from zhibu_app.scheduling.runner import run_scheduling
import logging
import traceback

logger = logging.getLogger(__name__)

@csrf_exempt
def scheduling_view(request):
    if request.method != "POST":
        logger.error("无效的请求方法: %s", request.method)
        return JsonResponse({
            "Flag": "0",
            "Message": {
                "Type": "MethodError",
                "Value": "无效的请求方法"
            },
            "Result": {}
        }, status=400)

    json_data = json.loads(request.body.decode("utf-8"))
    logger.info("收到有效 JSON 输入")
    result = run_scheduling(json_data)
    http_status = result.pop("http_status", 200)  # 读取并移除 http_status
    return JsonResponse(result, status=http_status)
