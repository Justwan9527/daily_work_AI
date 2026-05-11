import re
from collections import defaultdict


def get_customer(email_to):
    """
    提取客户名称：
    - 非 hikvision.com 优先
    - 用域名作为客户
    """

    emails = re.findall(r'[\w\.-]+@[\w\.-]+', email_to)

    for e in emails:
        if "hikvision.com" not in e:
            return e.split("@")[1].split(".")[0]

    return "内部"


def build_weekly_report(mails):
    """
    按客户汇总 + 周报结构
    """

    report = defaultdict(list)

    for m in mails:
        customer = get_customer(m["to"])
        report[customer].append(m["summary"])

    return report