import win32com.client
import pythoncom

def test_outlook():
    """בדיקה פשוטה אם Outlook עובד"""
    try:
        print("🔄 מנסה להתחבר ל-Outlook...")
        pythoncom.CoInitialize()
        
        outlook = win32com.client.Dispatch("Outlook.Application")
        print("✅ התחברות ל-Outlook הצליחה!")
        
        # קבלת המרחב הראשי
        namespace = outlook.GetNamespace("MAPI")
        print("✅ קבלת MAPI namespace הצליחה!")
        
        # קבלת תיקיית Drafts
        drafts_folder = namespace.GetDefaultFolder(16)  # 16 = olFolderDrafts
        print(f"✅ תיקיית Drafts נמצאה: {drafts_folder.Name}")
        print(f"📊 כמות טיוטות קיימות: {drafts_folder.Items.Count}")
        
        # יצירת טיוטה
        print("\n🔄 יוצר טיוטת בדיקה...")
        mail = outlook.CreateItem(0)
        mail.Subject = "בדיקה - טיוטה"
        mail.To = "test@example.com"
        mail.Body = "זוהי טיוטת בדיקה"
        
        # שמירה
        mail.Save()
        print("✅ טיוטה נשמרה!")
        
        # בדיקה אם הטיוטה באמת נוספה
        print(f"📊 כמות טיוטות עכשיו: {drafts_folder.Items.Count}")
        
        # הצגת הטיוטה האחרונה
        if drafts_folder.Items.Count > 0:
            last_draft = drafts_folder.Items.GetLast()
            print(f"\n📧 הטיוטה האחרונה:")
            print(f"   נושא: {last_draft.Subject}")
            print(f"   נמען: {last_draft.To}")
            
        print("\n✨ הכל עבד בהצלחה! הבעיה אינה ב-Outlook.")
        
    except Exception as e:
        print(f"\n❌ שגיאה: {e}")
        print("\n💡 אפשרויות:")
        print("   1. Outlook לא מותקן")
        print("   2. Outlook לא מוגדר עם חשבון מייל")
        print("   3. אין הרשאות מספיקות")
        
    finally:
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    test_outlook()