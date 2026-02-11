import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from docx import Document
import threading
import time
import os
import sys
from datetime import datetime

# Gerekli kütüphaneleri otomatik kontrol etme fonksiyonu
def install(package):
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", package])

class PasswordChangerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("MEB LDAP Şifre Değiştirici")
        self.root.geometry("600x550")
        self.root.configure(bg="#f0f0f0")

        # Başlık
        tk.Label(root, text="LDAP Otomatik Şifre Değiştirme", font=("Segoe UI", 16, "bold"), bg="#f0f0f0", fg="#333").pack(pady=15)

        # Dosya Seçme Alanı
        frame_file = tk.Frame(root, bg="#f0f0f0")
        frame_file.pack(pady=10)
        
        self.file_path = tk.StringVar()
        tk.Entry(frame_file, textvariable=self.file_path, width=40, font=("Segoe UI", 10)).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_file, text="Excel Dosyası Seç", command=self.select_file, bg="#0078d7", fg="white", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)

        # Bilgilendirme
        info_text = "Excel dosyanızda şu başlıklar olmalıdır:\nKullanıcı Adı | Mevcut Şifre | Yeni Şifre"
        tk.Label(root, text=info_text, font=("Segoe UI", 9), bg="#f0f0f0", fg="#666").pack(pady=5)

        # Başlat Butonu
        tk.Button(root, text="PROGRAMI BAŞLAT", command=self.start_process_thread, bg="#28a745", fg="white", font=("Segoe UI", 12, "bold"), width=30, height=2).pack(pady=15)

        # Log Alanı
        tk.Label(root, text="İşlem Durumu:", bg="#f0f0f0", font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=20)
        self.log_area = scrolledtext.ScrolledText(root, width=65, height=12, font=("Consolas", 9))
        self.log_area.pack(pady=5)

    def select_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        self.file_path.set(filename)

    def log(self, message):
        self.log_area.insert(tk.END, f"[{datetime.now().strftime('%H:%M:%S')}] {message}\n")
        self.log_area.see(tk.END)

    def start_process_thread(self):
        if not self.file_path.get():
            messagebox.showwarning("Uyarı", "Lütfen önce Excel dosyasını seçin.")
            return
        t = threading.Thread(target=self.run_automation)
        t.start()

    def run_automation(self):
        self.log("Otomasyon hazırlanıyor...")
        excel_path = self.file_path.get()
        
        try:
            df = pd.read_excel(excel_path)
        except Exception as e:
            self.log(f"Excel hatası: {e}")
            return

        self.log("Google Chrome başlatılıyor...")
        
        try:
            options = webdriver.ChromeOptions()
            options.add_argument("--start-maximized")
            driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
        except Exception as e:
            self.log(f"Tarayıcı hatası: {e}\nChrome tarayıcınızın güncel olduğundan emin olun.")
            return

        report_data = []
        target_url = "https://bys.eba.gov.tr/ldap"

        for index, row in df.iterrows():
            user = str(row['Kullanıcı Adı'])
            old_pass = str(row['Mevcut Şifre'])
            new_pass = str(row['Yeni Şifre'])

            self.log(f"İşleniyor: {user}")
            
            try:
                driver.get(target_url)
                time.sleep(2) # Sayfa yüklenmesi için bekleme

                # Form doldurma
                driver.find_element(By.XPATH, "//input[@placeholder='LDAP kullanıcı adınızı girin']").send_keys(user)
                driver.find_element(By.XPATH, "//input[@placeholder='Mevcut şifrenizi girin']").send_keys(old_pass)
                driver.find_element(By.XPATH, "//input[@placeholder='Yeni şifrenizi girin']").send_keys(new_pass)
                driver.find_element(By.XPATH, "//input[@placeholder='Yeni şifrenizi tekrar girin']").send_keys(new_pass)
                
                # Butona tıkla
                submit_btn = driver.find_element(By.XPATH, "//button[contains(text(), 'Şifreyi Değiştir')]")
                # Buton görünür olana kadar bekleme veya JS ile tıklama gerekebilir, şimdilik direct click:
                submit_btn.click()

                time.sleep(3) # Sonucu görmek için bekle

                # Basit başarı kontrolü (Sayfa kaynağında hata/başarı metni arama)
                page_source = driver.page_source.lower()
                status = "Bilinmiyor"
                detay = "İşlem yapıldı"

                if "hatalı" in page_source or "yanlış" in page_source:
                    status = "HATA"
                    detay = "Hatalı şifre veya kullanıcı adı uyarısı."
                elif "başarılı" in page_source or "değiştirildi" in page_source:
                    status = "BAŞARILI"
                    detay = "Şifre değiştirildi."
                
                report_data.append({"Kullanıcı": user, "Durum": status, "Detay": detay})
                self.log(f"Sonuç ({user}): {status}")

            except Exception as e:
                self.log(f"Hata ({user}): {str(e)[:50]}...")
                report_data.append({"Kullanıcı": user, "Durum": "SİSTEM HATASI", "Detay": str(e)})

        driver.quit()
        
        # Raporlama
        try:
            doc = Document()
            doc.add_heading('Şifre Değiştirme Raporu', 0)
            table = doc.add_table(rows=1, cols=3)
            table.style = 'Table Grid'
            hdr = table.rows[0].cells
            hdr[0].text = 'Kullanıcı'; hdr[1].text = 'Durum'; hdr[2].text = 'Detay'

            for item in report_data:
                row = table.add_row().cells
                row[0].text = item['Kullanıcı']
                row[1].text = item['Durum']
                row[2].text = item['Detay']

            save_name = f"Rapor_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
            doc.save(save_name)
            self.log(f"TAMAMLANDI. Rapor: {save_name}")
            messagebox.showinfo("Bitti", f"İşlemler tamamlandı.\nRapor dosyası oluşturuldu: {save_name}")
        except Exception as e:
            self.log(f"Rapor kaydetme hatası: {e}")

if __name__ == "__main__":
    # Gerekli kütüphaneleri kontrol et ve yoksa yükle
    try:
        import pandas
        import selenium
        import docx
        import webdriver_manager
    except ImportError:
        # Eğer bu dosya doğrudan çalıştırılıyorsa ve kütüphaneler yoksa uyar
        pass 

    root = tk.Tk()
    app = PasswordChangerApp(root)
    root.mainloop()