import tkinter as tk
from tkinter import messagebox, Toplevel, Label, Entry, Button, Frame, ttk
import os
import glob
import win32com.client as win32
import traceback
import sqlite3

class DatabaseManager:
    def __init__(self, db_path="contacts.db"):
        self.db_path = db_path
        self.init_database()

    def init_database(self):
        """データベースとテーブルの初期化"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            
            # 部署テーブル
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS departments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL UNIQUE,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            
            # 連絡先テーブル
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS contacts (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    last_name TEXT NOT NULL,
                    last_furigana TEXT,
                    first_name TEXT,
                    first_furigana TEXT,
                    phone TEXT NOT NULL,
                    department_id INTEGER,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (department_id) REFERENCES departments (id)
                )
            """)
            
            # 初期部署データの挿入
            departments = [
                "クリニック_連絡帳", "本部_事業サポ_連絡帳", "地域連携推進_連絡帳", "院長自宅_連絡帳",
                "デイケアほほえみ開明_連絡帳", "居宅介護支援_連絡帳", "Okucho_連絡帳", "Irisaki_連絡帳",
                "五城_連絡帳", "訪問看護_連絡帳", "花むすび開明_連絡帳", "東五城_連絡帳", "看多機_訪問介護_連絡帳",
                "定期巡回_連絡帳", "ヒューマン_連絡帳", "介護事業部_連絡帳", "デイサービスほほえみ開明_連絡帳",
                "全ての連絡帳"
            ]
            
            for dept in departments:
                cursor.execute("INSERT OR IGNORE INTO departments (name) VALUES (?)", (dept,))
            
            conn.commit()

    def get_departments(self):
        """すべての部署を取得"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT id, name FROM departments ORDER BY name")
            return cursor.fetchall()

    def add_contact(self, last_name, last_furigana, first_name, first_furigana, phone, department_name):
        """連絡先を追加"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            # 部署IDを取得
            cursor.execute("SELECT id FROM departments WHERE name = ?", (department_name,))
            dept_result = cursor.fetchone()
            department_id = dept_result[0] if dept_result else None
            
            cursor.execute("""
                INSERT INTO contacts (last_name, last_furigana, first_name, first_furigana, phone, department_id)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (last_name, last_furigana, first_name, first_furigana, phone, department_id))
            conn.commit()

    def get_contacts_by_department(self, department_name):
        """特定の部署の連絡先を取得"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            if department_name == "全ての連絡帳":
                cursor.execute("""
                    SELECT c.id, c.last_name, c.last_furigana, c.first_name, c.first_furigana, c.phone, d.name
                    FROM contacts c
                    LEFT JOIN departments d ON c.department_id = d.id
                    ORDER BY c.last_name, c.first_name
                """)
            else:
                cursor.execute("""
                    SELECT c.id, c.last_name, c.last_furigana, c.first_name, c.first_furigana, c.phone, d.name
                    FROM contacts c
                    JOIN departments d ON c.department_id = d.id
                    WHERE d.name = ?
                    ORDER BY c.last_name, c.first_name
                """, (department_name,))
            return cursor.fetchall()

    def search_contacts(self, search_term, department_name=None):
        """連絡先を検索"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            search_pattern = f"%{search_term}%"
            
            if department_name and department_name != "全ての連絡帳":
                cursor.execute("""
                    SELECT c.id, c.last_name, c.last_furigana, c.first_name, c.first_furigana, c.phone, d.name
                    FROM contacts c
                    JOIN departments d ON c.department_id = d.id
                    WHERE d.name = ? AND (
                        c.last_name LIKE ? OR 
                        c.last_furigana LIKE ? OR 
                        c.first_name LIKE ? OR 
                        c.first_furigana LIKE ? OR 
                        c.phone LIKE ?
                    )
                    ORDER BY c.last_name, c.first_name
                """, (department_name, search_pattern, search_pattern, search_pattern, search_pattern, search_pattern))
            else:
                cursor.execute("""
                    SELECT c.id, c.last_name, c.last_furigana, c.first_name, c.first_furigana, c.phone, d.name
                    FROM contacts c
                    LEFT JOIN departments d ON c.department_id = d.id
                    WHERE (
                        c.last_name LIKE ? OR 
                        c.last_furigana LIKE ? OR 
                        c.first_name LIKE ? OR 
                        c.first_furigana LIKE ? OR 
                        c.phone LIKE ?
                    )
                    ORDER BY c.last_name, c.first_name
                """, (search_pattern, search_pattern, search_pattern, search_pattern, search_pattern))
            return cursor.fetchall()

    def update_contact(self, contact_id, last_name, last_furigana, first_name, first_furigana, phone, department_name):
        """連絡先を更新"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            # 部署IDを取得
            cursor.execute("SELECT id FROM departments WHERE name = ?", (department_name,))
            dept_result = cursor.fetchone()
            department_id = dept_result[0] if dept_result else None
            
            cursor.execute("""
                UPDATE contacts 
                SET last_name = ?, last_furigana = ?, first_name = ?, first_furigana = ?, 
                    phone = ?, department_id = ?, updated_at = CURRENT_TIMESTAMP
                WHERE id = ?
            """, (last_name, last_furigana, first_name, first_furigana, phone, department_id, contact_id))
            conn.commit()

    def delete_contact(self, contact_id):
        """連絡先を削除"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM contacts WHERE id = ?", (contact_id,))
            conn.commit()

    def get_contact_by_id(self, contact_id):
        """IDで連絡先を取得"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT c.id, c.last_name, c.last_furigana, c.first_name, c.first_furigana, c.phone, d.name
                FROM contacts c
                LEFT JOIN departments d ON c.department_id = d.id
                WHERE c.id = ?
            """, (contact_id,))
            return cursor.fetchone()

    def export_contacts_to_vcf(self, department_name=None):
        """連絡先をVCF形式でエクスポート"""
        contacts = self.get_contacts_by_department(department_name) if department_name else self.get_contacts_by_department("全ての連絡帳")
        vcf_content = ""
        
        for contact in contacts:
            _, last_name, last_furigana, first_name, first_furigana, phone, _ = contact
            vcf_content += (
                f"BEGIN:VCARD\n"
                f"VERSION:3.0\n"
                f"N:{last_name};{first_name};;;\n"
                f"FN:{first_name} {last_name}\n"
                f"X-PHONETIC-FIRST-NAME:{first_furigana}\n"
                f"X-PHONETIC-LAST-NAME:{last_furigana}\n"
                f"TEL;type=WORK,VOICE:{phone}\n"
                f"END:VCARD\n\n"
            )
        
        return vcf_content

class EditContactDialog:
    def __init__(self, parent, last_name="", last_furigana="", first_name="", first_furigana="", phone=""):
        """編集・追加ダイアログの初期化"""
        self.top = Toplevel(parent)
        self.top.title("連絡先の編集")
        self.top.geometry("450x430")  # ダイアログサイズ設定
        self.center_window(parent)

        # 姓フィールド
        self.last_name_label = Label(self.top, text="姓", font=("Arial", 14))
        self.last_name_label.pack(pady=5)
        self.last_name_entry = Entry(self.top, font=("Arial", 14))
        self.last_name_entry.pack(pady=5)
        self.last_name_entry.insert(0, last_name)

        # 姓のフリガナフィールド
        self.last_furigana_label = Label(self.top, text="姓のフリガナ", font=("Arial", 14))
        self.last_furigana_label.pack(pady=5)
        self.last_furigana_entry = Entry(self.top, font=("Arial", 14))
        self.last_furigana_entry.pack(pady=5)
        self.last_furigana_entry.insert(0, last_furigana)

        # 名前フィールド
        self.first_name_label = Label(self.top, text="名前", font=("Arial", 14))
        self.first_name_label.pack(pady=5)
        self.first_name_entry = Entry(self.top, font=("Arial", 14))
        self.first_name_entry.pack(pady=5)
        self.first_name_entry.insert(0, first_name)

        # 名前のフリガナフィールド
        self.first_furigana_label = Label(self.top, text="名前のフリガナ", font=("Arial", 14))
        self.first_furigana_label.pack(pady=5)
        self.first_furigana_entry = Entry(self.top, font=("Arial", 14))
        self.first_furigana_entry.pack(pady=5)
        self.first_furigana_entry.insert(0, first_furigana)

        # 電話番号フィールド
        self.phone_label = Label(self.top, text="電話番号（勤務先）", font=("Arial", 14))
        self.phone_label.pack(pady=5)
        self.phone_entry = Entry(self.top, font=("Arial", 14))
        self.phone_entry.pack(pady=5)
        self.phone_entry.insert(0, phone)

        # OKボタンとキャンセルボタン
        self.ok_button = Button(self.top, text="OK", command=self.on_ok, font=("Arial", 14))
        self.ok_button.pack(side="left", padx=10, pady=10)
        self.cancel_button = Button(self.top, text="キャンセル", command=self.on_cancel, font=("Arial", 14))
        self.cancel_button.pack(side="right", padx=10, pady=10)

        self.result = None

    def center_window(self, parent):
        """ダイアログウィンドウを親ウィンドウの中央に配置"""
        parent_x = parent.winfo_rootx()
        parent_y = parent.winfo_rooty()
        parent_width = parent.winfo_width()
        parent_height = parent.winfo_height()
        dialog_width = 450
        dialog_height = 430

        x = parent_x + (parent_width - dialog_width) // 2
        y = parent_y + (parent_height - dialog_height) // 2

        self.top.geometry(f"{dialog_width}x{dialog_height}+{x}+{y}")

    def on_ok(self):
        """OKボタンが押されたとき、結果を設定してウィンドウを閉じる"""
        self.result = (
            self.last_name_entry.get(),
            self.last_furigana_entry.get(),
            self.first_name_entry.get(),
            self.first_furigana_entry.get(),
            self.phone_entry.get()
        )
        self.top.destroy()

    def on_cancel(self):
        """キャンセルボタンが押されたとき、結果をNoneにしてウィンドウを閉じる"""
        self.result = None
        self.top.destroy()

def edit_contact_dialog(parent, last_name="", last_furigana="", first_name="", first_furigana="", phone=""):
    """編集・追加ダイアログを開いて結果を返す"""
    dialog = EditContactDialog(parent, last_name, last_furigana, first_name, first_furigana, phone)
    parent.wait_window(dialog.top)
    return dialog.result

class VCardApp:
    def __init__(self, root):
        """アプリの初期化"""
        self.root = root
        self.root.title("Contact Manager")
        self.root.geometry("1000x800")  # メイン画面のサイズを設定

        # データベース管理クラスの初期化
        self.db_manager = DatabaseManager()

        # 部署名のリストをデータベースから取得
        departments = self.db_manager.get_departments()
        self.dir_names = [dept[1] for dept in departments]  # dept[1] は部署名

        # エクスポート用ディレクトリの作成
        base_dir = os.getcwd()
        self.integrated_contacts_dir = os.path.join(base_dir, "エクスポート連絡帳")
        os.makedirs(self.integrated_contacts_dir, exist_ok=True)

        # ドロップダウンメニューの作成
        self.selected_folder = tk.StringVar(value=self.dir_names[0])
        self.dropdown = ttk.Combobox(root, textvariable=self.selected_folder, values=self.dir_names, font=("Arial", 14))
        self.dropdown.grid(row=0, column=0, columnspan=2, padx=10, pady=10)
        self.dropdown.bind("<<ComboboxSelected>>", self.on_folder_changed)

        # 姓フィールド
        self.last_name_label = tk.Label(root, text="姓", font=("Arial", 14))
        self.last_name_label.grid(row=1, column=0, padx=10, pady=10)
        self.last_name_entry = tk.Entry(root, width=40, font=("Arial", 14))
        self.last_name_entry.grid(row=1, column=1, padx=10, pady=10)
        self.last_name_entry.config(state='readonly')  # 編集不可に設定

        # 姓のフリガナフィールド
        self.last_furigana_label = tk.Label(root, text="姓のフリガナ", font=("Arial", 14))
        self.last_furigana_label.grid(row=2, column=0, padx=10, pady=10)
        self.last_furigana_entry = tk.Entry(root, width=40, font=("Arial", 14))
        self.last_furigana_entry.grid(row=2, column=1, padx=10, pady=10)
        self.last_furigana_entry.config(state='readonly')  # 編集不可に設定

        # 名前フィールド
        self.first_name_label = tk.Label(root, text="名前", font=("Arial", 14))
        self.first_name_label.grid(row=3, column=0, padx=10, pady=10)
        self.first_name_entry = tk.Entry(root, width=40, font=("Arial", 14))
        self.first_name_entry.grid(row=3, column=1, padx=10, pady=10)
        self.first_name_entry.config(state='readonly')  # 編集不可に設定

        # 名前のフリガナフィールド
        self.first_furigana_label = tk.Label(root, text="名前のフリガナ", font=("Arial", 14))
        self.first_furigana_label.grid(row=4, column=0, padx=10, pady=10)
        self.first_furigana_entry = tk.Entry(root, width=40, font=("Arial", 14))
        self.first_furigana_entry.grid(row=4, column=1, padx=10, pady=10)
        self.first_furigana_entry.config(state='readonly')  # 編集不可に設定

        # 電話番号フィールド
        self.phone_label = tk.Label(root, text="電話番号（勤務先）", font=("Arial", 14))
        self.phone_label.grid(row=5, column=0, padx=10, pady=10)
        self.phone_entry = tk.Entry(root, width=40, font=("Arial", 14))
        self.phone_entry.grid(row=5, column=1, padx=10, pady=10)
        self.phone_entry.config(state='readonly')  # 編集不可に設定

        # 検索フィールド
        self.search_label = tk.Label(root, text="検索", font=("Arial", 14))
        self.search_label.grid(row=1, column=2, padx=10, pady=10)
        self.search_entry = tk.Entry(root, width=20, font=("Arial", 14))
        self.search_entry.grid(row=1, column=3, padx=10, pady=10)
        self.search_entry.bind('<KeyRelease>', self.search_contacts)  # 検索イベントのバインディング

        # クリアボタンの配置を検索フィールドの下に移動
        self.clear_button = tk.Button(root, text="クリア", command=self.clear_search, width=10, font=("Arial", 14))
        self.clear_button.grid(row=2, column=3, padx=10, pady=10)

        # ボタンフレーム
        button_frame = Frame(root)
        button_frame.grid(row=6, column=0, columnspan=5, sticky='w')

        # 各ボタンの設定
        self.add_button = tk.Button(button_frame, text="追加", command=self.add_contact, width=10, font=("Arial", 14))
        self.add_button.pack(side="left", padx=5, pady=10)

        self.edit_button = tk.Button(button_frame, text="編集", command=self.edit_contact, width=10, font=("Arial", 14))
        self.edit_button.pack(side="left", padx=5, pady=10)

        self.delete_button = tk.Button(button_frame, text="削除", command=self.delete_contact, width=10, font=("Arial", 14))
        self.delete_button.pack(side="left", padx=5, pady=10)

        self.export_button = tk.Button(button_frame, text="エクスポート", command=self.export_all_contacts, width=10, font=("Arial", 14))
        self.export_button.pack(side="left", padx=5, pady=10)

        self.send_button = tk.Button(button_frame, text="送信", command=self.send_email, width=10, font=("Arial", 14))
        self.send_button.pack(side="left", padx=5, pady=10)

        # 連絡先一覧リストボックス
        self.listbox = tk.Listbox(root, selectmode=tk.SINGLE, width=100, height=20, font=("Arial", 12))
        self.listbox.grid(row=7, columnspan=5, padx=10, pady=10)
        self.listbox.bind('<<ListboxSelect>>', self.on_select)

        # 連絡先を読み込み表示
        self.load_contacts()

    def on_folder_changed(self, event):
        """ドロップダウンメニューの選択が変更されたときに、対応する連絡先を読み込む"""
        self.load_contacts()

    def get_current_department(self):
        """現在選択されている部署名を取得"""
        return self.selected_folder.get()

    def add_contact(self):
        """新しい連絡先を追加"""
        result = edit_contact_dialog(self.root)
        if result:
            last_name, last_furigana, first_name, first_furigana, phone = result
            if not last_name:
                messagebox.showerror("エラー", "姓を入力してください")
                return
            if not phone:
                messagebox.showerror("エラー", "電話番号を入力してください")
                return

            # 現在選択されている部署に連絡先を追加
            current_department = self.get_current_department()
            if current_department == "全ての連絡帳":
                # 「全ての連絡帳」が選択されている場合は、最初の部署に追加
                current_department = self.dir_names[0]
            
            self.db_manager.add_contact(last_name, last_furigana, first_name, first_furigana, phone, current_department)
            self.load_contacts()  # リストを更新
            self.clear_entries()

            messagebox.showinfo("追加完了", "新しい連絡先が追加されました。")

    def delete_contact(self):
        """選択した連絡先を削除"""
        selected = self.listbox.curselection()
        if not selected:
            messagebox.showwarning("警告", "連絡先が選択されていません")
            return

        response = messagebox.askyesno("確認", "本当に削除しますか？")
        if response:
            # 選択された項目からcontact_idを取得
            selected_index = selected[0]
            if hasattr(self, 'current_contacts') and selected_index < len(self.current_contacts):
                contact_id = self.current_contacts[selected_index][0]  # IDは最初の要素
                self.db_manager.delete_contact(contact_id)
                self.load_contacts()
                messagebox.showinfo("削除完了", "連絡先が削除されました。")

    def edit_contact(self):
        """選択した連絡先を編集"""
        selected = self.listbox.curselection()
        if not selected:
            messagebox.showwarning("警告", "連絡先が選択されていません")
            return

        # 選択された項目からcontact情報を取得
        selected_index = selected[0]
        if not hasattr(self, 'current_contacts') or selected_index >= len(self.current_contacts):
            return
            
        contact = self.current_contacts[selected_index]
        contact_id, last_name, last_furigana, first_name, first_furigana, phone, department_name = contact

        result = edit_contact_dialog(self.root, last_name, last_furigana, first_name, first_furigana, phone)
        if result:
            new_last_name, new_last_furigana, new_first_name, new_first_furigana, new_phone = result
            
            # 現在の部署を維持（編集時に部署は変更しない）
            current_department = department_name if department_name else self.get_current_department()
            
            self.db_manager.update_contact(contact_id, new_last_name, new_last_furigana, 
                                         new_first_name, new_first_furigana, new_phone, current_department)
            self.load_contacts()
            messagebox.showinfo("編集完了", "連絡先が編集されました。")

    def on_select(self, event):
        """リストから選択した連絡先を入力フィールドに表示"""
        selected = self.listbox.curselection()
        if selected:
            selected_index = selected[0]
            if hasattr(self, 'current_contacts') and selected_index < len(self.current_contacts):
                contact = self.current_contacts[selected_index]
                _, last_name, last_furigana, first_name, first_furigana, phone, _ = contact
                
                self.last_name_entry.config(state='normal')
                self.last_name_entry.delete(0, tk.END)
                self.last_name_entry.insert(0, last_name)
                self.last_name_entry.config(state='readonly')

                self.last_furigana_entry.config(state='normal')
                self.last_furigana_entry.delete(0, tk.END)
                self.last_furigana_entry.insert(0, last_furigana or "")
                self.last_furigana_entry.config(state='readonly')

                self.first_name_entry.config(state='normal')
                self.first_name_entry.delete(0, tk.END)
                self.first_name_entry.insert(0, first_name or "")
                self.first_name_entry.config(state='readonly')

                self.first_furigana_entry.config(state='normal')
                self.first_furigana_entry.delete(0, tk.END)
                self.first_furigana_entry.insert(0, first_furigana or "")
                self.first_furigana_entry.config(state='readonly')

                self.phone_entry.config(state='normal')
                self.phone_entry.delete(0, tk.END)
                self.phone_entry.insert(0, phone)
                self.phone_entry.config(state='readonly')

    def load_contacts(self):
        """データベースから連絡先を読み込み、リストに表示"""
        self.listbox.delete(0, tk.END)
        current_department = self.get_current_department()
        
        # データベースから連絡先を取得
        self.current_contacts = self.db_manager.get_contacts_by_department(current_department)
        
        for contact in self.current_contacts:
            _, last_name, last_furigana, first_name, first_furigana, phone, _ = contact
            display_name = f"{last_name}：{last_furigana or ''}：{first_name or ''}：{first_furigana or ''}：{phone}"
            self.listbox.insert(tk.END, display_name)

    def search_contacts(self, event):
        """検索ボックスの入力に応じて連絡先をフィルタリング"""
        search_term = self.search_entry.get().lower()
        self.listbox.delete(0, tk.END)
        
        if search_term == "":
            # 検索文字列が空の場合、すべての連絡先を再表示
            self.load_contacts()
        else:
            # データベースで検索
            current_department = self.get_current_department()
            self.current_contacts = self.db_manager.search_contacts(search_term, current_department)
            
            for contact in self.current_contacts:
                _, last_name, last_furigana, first_name, first_furigana, phone, _ = contact
                display_name = f"{last_name}：{last_furigana or ''}：{first_name or ''}：{first_furigana or ''}：{phone}"
                self.listbox.insert(tk.END, display_name)

    def export_all_contacts(self):
        """すべての連絡先を1つのVCFファイルにエクスポート"""
        current_department = self.get_current_department()
        
        # データベースからVCF形式でエクスポート
        vcf_content = self.db_manager.export_contacts_to_vcf(current_department)
        
        if current_department == "全ての連絡帳":
            output_file = os.path.join(self.integrated_contacts_dir, "アドレス帳.vcf")
        else:
            output_file = os.path.join(self.integrated_contacts_dir, f"{current_department}.vcf")

        with open(output_file, "w", encoding="utf-8") as file:
            file.write(vcf_content)
        messagebox.showinfo("エクスポート", f"連絡先が{output_file}にエクスポートされました")

    def send_email(self):
        """エクスポートされたVCFファイルを添付してメールを送信"""
        try:
            current_department = self.get_current_department()
            if current_department == "全ての連絡帳":
                attachment_path = os.path.join(self.integrated_contacts_dir, "アドレス帳.vcf")
            else:
                attachment_path = os.path.join(self.integrated_contacts_dir, f"{current_department}.vcf")

            if not os.path.exists(attachment_path):
                # ファイルが存在しない場合は、まずエクスポートを実行
                self.export_all_contacts()
            
            outlook = win32.Dispatch('outlook.application')
            mail = outlook.CreateItem(0)
            mail.Attachments.Add(attachment_path)
            mail.Display(True)
        except Exception as e:
            error_message = f"メールの送信に失敗しました: {str(e)}"
            detailed_error = traceback.format_exc()
            messagebox.showerror("エラー", error_message)
            
            with open("error_log.txt", "w", encoding="utf-8") as log_file:
                log_file.write(f"{error_message}\n{detailed_error}")

    def clear_search(self):
        """検索フィールドのクリア"""
        self.search_entry.delete(0, tk.END)
        self.load_contacts()

    def clear_entries(self):
        """すべての入力フィールドをクリア"""
        self.first_name_entry.config(state='normal')
        self.first_name_entry.delete(0, tk.END)
        self.first_name_entry.config(state='readonly')

        self.first_furigana_entry.config(state='normal')
        self.first_furigana_entry.delete(0, tk.END)
        self.first_furigana_entry.config(state='readonly')

        self.last_name_entry.config(state='normal')
        self.last_name_entry.delete(0, tk.END)
        self.last_name_entry.config(state='readonly')

        self.last_furigana_entry.config(state='normal')
        self.last_furigana_entry.delete(0, tk.END)
        self.last_furigana_entry.config(state='readonly')

        self.phone_entry.config(state='normal')
        self.phone_entry.delete(0, tk.END)
        self.phone_entry.config(state='readonly')

if __name__ == "__main__":
    root = tk.Tk()
    app = VCardApp(root)
    root.mainloop()
