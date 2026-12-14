"""批量合同编号和签订日期；预览纯计算，写入由批次事务负责。"""
import re
from datetime import timedelta
from excel_contract import parse_date


def sequence_plan(records, start_number, start_date, skip_weekends=True, serial_width=None):
    if not records:
        raise ValueError('请先勾选需要批量排列的合同。')
    number = str(start_number or '').strip()
    match = re.fullmatch(r'(.*?)([0-9]+)', number)
    if not match:
        raise ValueError('起始合同号需要以数字结尾，例如 HT202612001。')
    prefix, digits = match.groups()
    explicit_width = serial_width not in (None, '')
    if explicit_width:
        try:
            width = int(serial_width)
        except (ValueError, TypeError):
            raise ValueError('流水号位数需要填写正整数，或留空自动识别。') from None
        if str(width) != str(serial_width).strip() or not 1 <= width <= len(digits):
            raise ValueError('流水号位数不能超过合同号末尾连续数字的长度，且必须大于零。')
        prefix = number[:-width]
        digits = number[-width:]
    width = len(digits)
    first = int(digits)
    if explicit_width and first + len(records) - 1 >= 10 ** width:
        raise ValueError('排列后的流水号超出所选位数，请增加流水号位数或减少勾选合同。')
    day = parse_date(start_date)
    if day is None:
        raise ValueError('请填写起始合同签订日期。')
    output = []
    try:
        for index, record in enumerate(records):
            if skip_weekends:
                while day.weekday() >= 5:
                    day += timedelta(days=1)
            output.append({'id': record['id'], 'index': record['index'],
                           'contract_no': prefix + str(first + index).zfill(width),
                           'contract_date': day.isoformat()})
            if index + 1 < len(records):
                day += timedelta(days=1)
    except OverflowError as error:
        raise ValueError('排列日期超出支持范围，请调整起始日期或合同数量。') from error
    return output
