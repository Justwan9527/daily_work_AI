from collections import defaultdict

from outlook_reader import get_sent_mails
from ai_summary import summarize
from excel_writer import write_to_excel


def get_customer_from_email(email):
    """
    用邮箱后缀作为客户名称
    """

    if not email:
        return "未知"

    email = email.strip().lower()

    if "@" not in email:
        return "未知"

    return email.split("@")[-1]


def main():

    print("读取邮件...")

    mails = get_sent_mails(7)

    print("共", len(mails), "封邮件")

    if len(mails) == 0:
        print("⚠ 没有邮件")
        return

    # =========================
    # ① 按主题分组
    # =========================
    grouped = defaultdict(list)

    for m in mails:
        subject = m.get("subject", "").strip()
        grouped[subject].append(m)

    results = []

    # =========================
    # ② 每个主题合并处理
    # =========================
    for subject, items in grouped.items():

        # 合并邮件内容
        full_body = "\n\n".join([i.get("body", "") for i in items])

        # 取最后一封邮件信息
        last_mail = items[-1]

        to = last_mail.get("to", "")
        customer = get_customer_from_email(to)

        # =========================
        # AI只调用一次
        # =========================
        summary = summarize(subject, full_body)

        results.append({
            "date": last_mail.get("date"),
            "customer": customer,
            "subject": subject,
            "summary": summary
        })

    print("\n===== AI总结完成 =====")

    for r in results:
        print(r["date"], r["customer"], r["summary"])

    # =========================
    # 写入Excel
    # =========================
    print("\n写入日报...")

    write_to_excel(results)

    print("生成周报...")
    print("完成")


if __name__ == "__main__":
    main()