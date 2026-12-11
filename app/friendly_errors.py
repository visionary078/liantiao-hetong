"""面向财务操作人的错误说明；技术信息由界面按需展开。"""
import re


def safe_detail(error):
    return re.sub(r"(?i)(?:sk-[A-Za-z0-9*_-]+|Bearer\s+\S+)", "[密钥已隐藏]", str(error))


def explain(error, action="处理", saved=""):
    detail = safe_detail(error)
    lower = detail.lower()
    if isinstance(error, PermissionError) or "permission denied" in lower or "拒绝访问" in detail:
        reason, step = "文件正在使用，或保存位置不允许写入。", "请保存并关闭对应 Excel 文件，或选择其他文件夹后重试。"
    elif "win32timezone" in lower or "no module named" in lower:
        reason, step = "程序缺少运行组件。", "请使用新版完整安装包重新解压运行，不要只复制 exe 文件。"
    elif "401" in detail or "403" in detail:
        reason, step = "API Key 未通过验证，或没有使用权限。", "请在 API 设置中核对完整 Key 和所属通道，再点击测试连接。"
    elif "402" in detail or "余额" in detail:
        reason, step = "识别服务账户余额不足。", "请检查服务商账户；标准条板链条可以使用本地识别。"
    elif "429" in detail:
        reason, step = "识别服务暂时繁忙。", "请稍后重试，不需要重新填写已确认的合同。"
    elif any(s in lower for s in ("timed out", "timeout", "urlopen", "connection", "getaddrinfo")):
        reason, step = "暂时无法连接识别服务。", "请检查网络后重试；标准条板链条可以使用本地识别。"
    elif "404" in detail or "model" in lower:
        reason, step = "当前识别模型或服务地址不可用。", "请在 API 设置中核对通道和模型，然后测试连接。"
    elif "没有检测到" in detail or "没有打开" in detail or "没有找到 WPS" in detail:
        reason, step = "尚未连接到可用的 WPS 表格或 Excel。", "请先打开链条表再重试，也可以点击“选择 Excel 文件”。"
    else:
        reason, step = detail or "本次操作未完成。", "请核对合同及文件后重试；仍失败时展开技术详情。"
    return f"{action}未完成：{reason}\n" + (f"{saved}\n" if saved else "") + f"下一步：{step}"
