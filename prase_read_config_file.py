# -*- coding: utf-8 -*-
"""
批量解析扫描配置文件夹中 _s.cfg 文件，汇总输出到 Excel。
兼容 Python 3.2+
"""

import os
import struct
import glob
from collections import OrderedDict
from openpyxl import Workbook

# ============================================================
# TAG -> (中文列名, 值类型)
# 值类型: "str" / "int" / "ip_port" / "ip" / "hex"
# ============================================================
TAG_MAP = OrderedDict([
    # 网络拨号
    (0x0001, ("拨号号码", "str")),
    (0x0002, ("APN", "str")),
    (0x0003, ("APN用户名", "str")),
    (0x0004, ("APN密码", "str")),
    (0x0005, ("拨号模式", "int")),
    (0x8227, ("备用APN", "str")),
    (0x8228, ("备用APN用户名", "str")),
    (0x8229, ("备用APN密码", "str")),
    # 服务器地址
    (0x0019, ("主站地址", "ip_port")),
    (0x800D, ("数据服务器地址", "ip_port")),
    (0x810E, ("备用服务器地址", "ip_port")),
    (0x800F, ("备用数据服务器地址", "ip_port")),
    # 设备标识
    (0x810A, ("设备ID", "str")),
    (0x8100, ("设备SN", "str")),
    (0x9000, ("设备SN(备份)", "str")),
    (0x81F6, ("资产编号", "str")),
    (0x81F7, ("厂商标识", "str")),
    (0x0023, ("站点编号", "str")),
    # 密码
    (0x8110, ("控制台密码", "str")),
    (0x8111, ("控制台管理密码", "str")),
    (0x8113, ("Web密码", "str")),
    (0x8114, ("Web管理密码", "str")),
    # 通信参数
    (0x819C, ("心跳超时(ms)", "int")),
    (0x819D, ("连接超时(ms)", "int")),
    (0x81A2, ("短路故障电流变化阈值", "int")),
    (0x819B, ("通信超时(ms)", "int")),
    (0x8003, ("数据端口", "int")),
    (0x8124, ("监听端口", "str")),
    (0x81DF, ("通信参数1", "int")),
    (0x81E3, ("通信参数2", "int")),
    (0x81EC, ("通信参数3", "int")),
    # 功能开关/模式
    (0x81A6, ("工作模式", "int")),
    (0x8219, ("故障指示器厂商名称", "int")),
    (0x81E8, ("电场判定启动阈值", "int")),
    (0x81F2, ("功能开关A", "int")),
    (0x81F3, ("功能开关B", "int")),
    (0x81F4, ("功能开关C", "int")),
    (0x8205, ("功能开关D", "int")),
    (0x81C6, ("功能开关E", "int")),
    (0x81DA, ("功能开关F", "int")),
    (0x81EB, ("功能开关G", "int")),
    (0x81F0, ("功能模式", "int")),
    (0x801D, ("功能开关H", "int")),
    (0x81F1, ("功能开关I", "int")),
    (0x810B, ("协议模式", "int")),
    (0x8163, ("传输模式", "int")),
    (0x819F, ("配置参数", "int")),
    (0x81A5, ("加密模式", "int")),
    (0x001A, ("连接类型", "int")),
    # 平台/管理
    (0x9007, ("管理平台URL", "str")),
    (0x8103, ("平台参数", "int")),
    (0x9004, ("平台参数(备份)", "int")),
    (0x8101, ("注册时间戳", "int")),
    (0x9003, ("注册时间戳(备份)", "int")),
    (0x9006, ("硬件参数1", "int")),
    (0x9005, ("硬件参数2", "int")),
    (0x9002, ("硬件参数3", "int")),
    # DNS
    (0x801A, ("DNS服务器", "ip")),
    (0x8019, ("备用DNS", "ip")),
    # 串口/其他
    (0x0011, ("串口参数1", "int")),
    (0x0012, ("串口参数2", "int")),
    (0x0013, ("串口参数3", "int")),
    (0x0014, ("串口参数4", "int")),
    (0x0015, ("串口参数5", "int")),
    (0x0017, ("串口参数6", "int")),
    (0x0018, ("串口参数7", "int")),
    (0x81C7, ("安全密钥", "str")),
    (0x8201, ("扩展开关A", "int")),
    (0x8017, ("扩展开关B", "int")),
    (0x806E, ("扩展开关C", "int")),
    (0x8208, ("扩展开关D", "int")),
    (0x8217, ("扩展开关E", "int")),
    (0x8209, ("扩展配置块", "hex")),
    (0x81A4, ("扩展参数1", "int")),
    (0x821A, ("扩展参数2", "int")),
    (0x821B, ("扩展参数3", "int")),
    (0x8004, ("扩展参数4", "int")),
    (0x801F, ("扩展参数5", "int")),
    (0x0020, ("扩展参数6", "int")),
    (0x8202, ("扩展参数7", "int")),
    (0x8221, ("扩展参数8", "int")),
    (0x8069, ("扩展参数9", "int")),
    (0x81E9, ("扩展参数10", "int")),
    (0x81EA, ("扩展参数11", "int")),
    (0x8117, ("扩展参数12", "int")),
    (0x001E, ("扩展参数13", "int")),
    (0x818D, ("扩展参数14", "int")),
    (0x8123, ("扩展字符串1", "str")),
    (0x8129, ("扩展字符串2", "str")),
    (0x81E0, ("扩展参数15", "int")),
    (0x81E1, ("扩展参数16", "int")),
    (0x81E2, ("扩展参数17", "int")),
    (0x81E4, ("扩展参数18", "int")),
    (0x820B, ("扩展参数19", "int")),
    (0x81A3, ("扩展参数20", "int")),
    (0x81D4, ("扩展参数21", "int")),
    (0x8211, ("扩展参数22", "int")),
    (0x820F, ("扩展参数23", "int")),
    (0x820D, ("扩展参数24", "int")),
    (0x820E, ("扩展参数25", "int")),
    (0x8218, ("扩展参数26", "int")),
    (0x81F9, ("扩展参数27", "int")),
    (0x820A, ("扩展参数28", "int")),
    (0x8116, ("扩展参数29", "int")),
    (0x8105, ("扩展参数30", "int")),
    (0x8118, ("扩展参数31", "int")),
    (0x81E7, ("扩展参数32", "int")),
    (0x8204, ("扩展参数33", "int")),
    (0x8213, ("扩展参数34", "int")),
    (0x81D8, ("扩展参数35", "int")),
    (0x81F8, ("扩展参数36", "int")),
    (0x819E, ("扩展参数37", "int")),
    (0x81A1, ("扩展参数38", "int")),
    (0x81D5, ("扩展参数39", "int")),
    (0x81A0, ("扩展参数40", "int")),
    (0x8203, ("扩展参数41", "int")),
    (0x8212, ("扩展参数42", "int")),
    (0x8215, ("扩展参数43", "int")),
    (0x8216, ("扩展参数44", "int")),
    (0x821C, ("扩展参数45", "int")),
    (0x8214, ("扩展参数46", "int")),
    (0x821F, ("扩展参数47", "int")),
    (0x8220, ("扩展参数48", "int")),
    (0x821D, ("扩展参数49", "int")),
    (0x821E, ("扩展参数50", "int")),
    (0x81FD, ("扩展参数51", "int")),
    (0x81FE, ("扩展参数52", "int")),
    (0x8200, ("扩展参数53", "int")),
    (0x8206, ("扩展参数54", "int")),
    (0x81FF, ("扩展参数55", "int")),
    (0x81ED, ("扩展参数56", "int")),
    (0x81DC, ("扩展参数57", "int")),
    (0x81D7, ("扩展参数58", "int")),
    (0x81D6, ("扩展参数59", "int")),
    (0x81D9, ("扩展参数60", "int")),
    (0x820C, ("扩展参数61", "int")),
    (0x8210, ("扩展参数62", "int")),
    (0x8008, ("扩展参数63", "int")),
    (0x8009, ("扩展参数64", "int")),
    (0x81EE, ("扩展参数65", "int")),
    (0x81E5, ("扩展参数66", "int")),
    (0x81E6, ("扩展参数67", "int")),
    (0x806A, ("扩展参数68", "int")),
    (0x806B, ("扩展参数69", "int")),
    (0x806C, ("扩展参数70", "int")),
    (0x806D, ("扩展参数71", "str")),
    (0x8172, ("扩展字符串3", "str")),
    (0x810D, ("扩展字符串4", "str")),
    (0x8125, ("扩展字符串5", "str")),
    (0x8126, ("扩展字符串6", "str")),
    (0x8127, ("扩展字符串7", "str")),
    (0x81D1, ("扩展字符串8", "str")),
    (0x81D2, ("扩展字符串9", "str")),
    (0x81D3, ("扩展字符串10", "str")),
])


def bytes_to_int(data):
    """将字节序列按大端序转为整数（兼容 Python 3.2）。"""
    result = 0
    for b in data:
        if isinstance(b, int):
            result = (result << 8) | b
        else:
            result = (result << 8) | ord(b)
        result = result
    return result


def bytes_to_hex(data):
    """将字节序列转为大写十六进制字符串（兼容 Python 3.2）。"""
    return ''.join('%02X' % (b if isinstance(b, int) else ord(b)) for b in data)


def byte_at(data, index):
    """获取字节的整数值（兼容 Python 3.2）。"""
    b = data[index]
    return b if isinstance(b, int) else ord(b)


def decode_ip_port(value):
    """将6字节数据解码为 IP:端口 格式。"""
    if len(value) != 6:
        return bytes_to_hex(value)
    ip = "%d.%d.%d.%d" % (byte_at(value, 0), byte_at(value, 1),
                           byte_at(value, 2), byte_at(value, 3))
    port = struct.unpack(">H", value[4:6])[0]
    return "%s:%d" % (ip, port)


def decode_ip(value):
    """将4字节数据解码为 IP 格式。"""
    if len(value) != 4:
        return bytes_to_hex(value)
    return "%d.%d.%d.%d" % (byte_at(value, 0), byte_at(value, 1),
                             byte_at(value, 2), byte_at(value, 3))


def decode_value(tag, value):
    """根据TAG类型解码VALUE字节，返回可读字符串或整数。"""
    if len(value) == 0:
        return ""

    # 查找TAG定义的值类型
    if tag in TAG_MAP:
        _, vtype = TAG_MAP[tag]
    else:
        vtype = None

    # IP+端口（6字节）
    if vtype == "ip_port":
        return decode_ip_port(value)

    # 纯IP（4字节）
    if vtype == "ip":
        return decode_ip(value)

    # 十六进制原样输出
    if vtype == "hex":
        return bytes_to_hex(value)

    # 字符串类型
    if vtype == "str":
        try:
            text = value.decode("ascii")
            return text.rstrip("\x00")
        except (UnicodeDecodeError, ValueError):
            return bytes_to_hex(value)

    # 整数类型（已知TAG）
    if vtype == "int":
        return bytes_to_int(value)

    # 未知TAG：尝试ASCII，否则按整数（<=4字节）或十六进制处理
    try:
        text = value.decode("ascii")
        if all(32 <= ord(c) < 127 for c in text):
            return text.rstrip("\x00")
    except (UnicodeDecodeError, ValueError):
        pass

    if len(value) <= 4:
        return bytes_to_int(value)

    return bytes_to_hex(value)


def get_column_name(tag):
    """返回TAG对应的列名。"""
    if tag in TAG_MAP:
        return TAG_MAP[tag][0]
    return "0x%04X" % tag


def parse_cfg_file(filepath):
    """
    解析单个 _s.cfg 文件。
    返回 (tlv_dict, version_str) 或 None（解析失败时）。
    tlv_dict: {tag: decoded_value_string, ...}
    对于重复TAG，值用分号拼接。
    """
    with open(filepath, "rb") as f:
        data = f.read()

    filename = os.path.basename(filepath)

    # 文件过小
    if len(data) < 14:
        print("[警告] 文件过小，跳过: %s" % filename)
        return None

    # 校验协议标识
    if byte_at(data, 0) != 0x5A:
        print("[警告] 协议标识不是0x5A，跳过: %s" % filename)
        return None

    # 校验配置帧头
    if data[6:10] != b"\xAA\x55\xAA\x55":
        print("[警告] 配置帧头不是AA55AA55，跳过: %s" % filename)
        return None

    # TLV数据长度
    tlv_length = struct.unpack(">H", data[10:12])[0]
    tlv_start = 12
    tlv_end = tlv_start + tlv_length

    # 解析TLV
    tlv_dict = OrderedDict()
    offset = tlv_start
    while offset + 4 <= tlv_end:
        tag = struct.unpack(">H", data[offset:offset + 2])[0]
        tlen = struct.unpack(">H", data[offset + 2:offset + 4])[0]

        if offset + 4 + tlen > len(data):
            print("[警告] TLV越界，停止解析当前文件: %s (TAG=0x%04X, offset=%d)"
                  % (filename, tag, offset))
            break

        value = data[offset + 4:offset + 4 + tlen]
        decoded = decode_value(tag, value)

        # 重复TAG用分号拼接
        if tag in tlv_dict:
            existing = tlv_dict[tag]
            if isinstance(existing, str):
                tlv_dict[tag] = "%s;%s" % (existing, decoded)
            else:
                tlv_dict[tag] = "%s;%s" % (str(existing), str(decoded))
        else:
            tlv_dict[tag] = decoded

        offset += 4 + tlen

    # 提取版本号：TLV区之后、校验(末尾2字节)之前
    version_str = ""
    if tlv_end < len(data) - 2:
        version_bytes = data[tlv_end:len(data) - 2]
        try:
            version_str = version_bytes.decode("ascii").strip("\x00").strip()
        except (UnicodeDecodeError, ValueError):
            version_str = bytes_to_hex(version_bytes)

    return tlv_dict, version_str


def extract_ip_from_filename(filename):
    """从文件名提取IP地址，如 '10.144.0.118_s.cfg' -> '10.144.0.118'。"""
    base = os.path.basename(filename)
    return base.replace("_s.cfg", "")


def get_app_dir():
    """获取程序所在目录（兼容 PyInstaller 打包后的 exe）。"""
    import sys
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def main():
    script_dir = get_app_dir()
    cfg_dir = os.path.join(script_dir, "扫描配置")
    output_file = os.path.join(script_dir, "配置汇总.xlsx")

    # 查找所有 _s.cfg 文件
    pattern = os.path.join(cfg_dir, "*_s.cfg")
    cfg_files = sorted(glob.glob(pattern))

    if not cfg_files:
        print("未找到任何 _s.cfg 文件，请检查 '扫描配置' 目录。")
        return

    print("共找到 %d 个配置文件，开始解析..." % len(cfg_files))

    # 第一轮：解析所有文件，收集全部TAG
    all_records = []          # [(ip, tlv_dict, version_str), ...]
    all_tags = OrderedDict()  # 保持TAG首次出现顺序

    for filepath in cfg_files:
        result = parse_cfg_file(filepath)
        if result is None:
            continue

        tlv_dict, version_str = result
        ip = extract_ip_from_filename(filepath)
        all_records.append((ip, tlv_dict, version_str))

        for tag in tlv_dict:
            if tag not in all_tags:
                all_tags[tag] = True

    if not all_records:
        print("没有成功解析的文件。")
        return

    print("成功解析 %d 个文件，共发现 %d 个不同的TAG配置项。"
          % (len(all_records), len(all_tags)))

    # 构建列顺序：IP地址 + 所有TAG列 + 版本号
    tag_list = list(all_tags.keys())
    headers = ["IP地址"] + [get_column_name(t) for t in tag_list] + ["版本号"]

    # 写入Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "配置汇总"

    # 写表头
    ws.append(headers)

    # 写数据行
    for ip, tlv_dict, version_str in all_records:
        row = [ip]
        for tag in tag_list:
            val = tlv_dict.get(tag, "")
            row.append(val)
        row.append(version_str)
        ws.append(row)

    # 保存
    wb.save(output_file)
    print("导出完成: %s" % output_file)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print("\n[错误] %s" % e)
    finally:
        import sys
        if getattr(sys, 'frozen', False):
            input("\n按回车键退出...")
