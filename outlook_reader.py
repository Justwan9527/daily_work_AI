import pythoncom
import win32com.client
from datetime import datetime


class OutlookReader:

    def __init__(self):
        pythoncom.CoInitialize()
        self.outlook = win32com.client.Dispatch("Outlook.Application")
        self.ns = self.outlook.GetNamespace("MAPI")

    def find_sent_folder(self):
        """
        找 Gmail / 已发邮件
        """
        for store in self.ns.Stores:
            try:
                root = store.GetRootFolder()

                for f1 in root.Folders:
                    for f2 in f1.Folders:

                        path = f2.FolderPath.lower()

                        if "gmail" in path and ("已发" in path or "sent" in path):
                            print("目标文件夹:", f2.FolderPath)
                            return f2

            except:
                continue

        return None

    def is_today(self, dt):
        """
        判断是否为今天（关键优化点）
        """
        try:
            if not dt:
                return False

            now = datetime.now()

            return (
                dt.year == now.year and
                dt.month == now.month and
                dt.day == now.day
            )
        except:
            return False

    def get_today_sent_mails(self):

        folder = self.find_sent_folder()

        if not folder:
            print("❌ 未找到已发送文件夹")
            return []

        items = folder.Items
        print("Items数量:", items.Count)

        mails = []

        for item in items:
            try:
                sent_time = item.SentOn

                if self.is_today(sent_time):
                    mails.append({
                        "subject": item.Subject,
                        "body": item.Body,
                        "to": item.To,
                        "date": sent_time
                    })

            except:
                continue

        print("今日邮件数量:", len(mails))
        return mails


# ===== 外部调用函数 =====
def get_sent_mails(days=None):
    """
    保持兼容旧接口，但实际只返回当天
    """
    return OutlookReader().get_today_sent_mails()