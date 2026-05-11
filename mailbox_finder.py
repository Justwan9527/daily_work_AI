import pythoncom
import win32com.client


def dump_folders(folder, path=""):
    try:
        current = path + "/" + folder.Name
        print(current)

        for sub in folder.Folders:
            dump_folders(sub, current)

    except:
        pass


def main():
    pythoncom.CoInitialize()

    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")

    print("=== STORES ===")

    for store in ns.Stores:
        try:
            root = store.GetRootFolder()
            print("\nSTORE:", store.DisplayName)
            dump_folders(root)

        except Exception as e:
            print("error:", e)


if __name__ == "__main__":
    main()