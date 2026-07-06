# -*- coding: utf-8 -*-
"""
TCMB EVDS Enflasyon Veri Çekici
--------------------------------
TCMB'nin EVDS (Elektronik Veri Dağıtım Sistemi) API'sinden TÜFE, Yİ-ÜFE ve
istenirse ek serileri, seçilen gün veya ay aralığı için çeker; sonucu tablo
olarak gösterir. İki çıktı yolu sunar:
  - "Panoya Kopyala": hızlı, tab-ayrılmış metin (Excel'e Ctrl+V ile yapıştırılır)
  - "Excel Dosyası Olarak Kaydet": gerçek .xlsx dosyası, yüzde sütunları
    Excel'in kendi "%" hücre formatıyla kaydedilir (bölgesel ayarlardan
    bağımsız, her zaman doğru görünür — sorun yaşarsan bunu tercih et).

Gereksinimler:
    pip install requests openpyxl

Kullanım:
    python tcmb_enflasyon_app.py
"""

import tkinter as tk
from tkinter import ttk, messagebox
import requests
import json
from datetime import datetime

EVDS_BASE_URL = "https://evds3.tcmb.gov.tr/igmevdsms-dis"

# Varsayılan olarak sunulan enflasyonla ilgili başlıca seriler.
# Değer: (EVDS_seri_kodları_listesi, formul_no)
#   formul_no -> EVDS 'formulas' parametresi:
#     0 = Düzey (Seviye)
#     1 = Bir önceki döneme göre yüzde değişim (aylık % değişim)
#     3 = Yıllık yüzde değişim (bir önceki yılın aynı dönemine göre)
#
# ÖNEMLİ TARİHÇE (Ulaş ile birlikte EVDS üzerinden doğrulandı):
# TCMB, TÜFE'yi 2025 yılında yeniden bazlamış: eski kod TP.FG.J0
# (2003=100) donmuş durumda (son verisi Ocak 2026), yerine yeni kod
# TP.TUKFIY2025.GENEL (2025=100) geçmiş. Geçmiş yılları kaybetmemek için
# yüzde değişim sütunlarında İKİ KODU ZİNCİRLİYORUZ: önce yeni kod
# denenir, o tarihte veri yoksa eski koddan tamamlanır (% değişim baz
# yılından bağımsız olduğu için bu ekleme sorunsuzdur). Ham endeks
# (Genel Endeks) için ise eski/yeni ayrı sütun tutuyoruz çünkü farklı baz
# yıllarının ham sayıları doğrudan karşılaştırılamaz/eklenemez.
DEFAULT_SERIES = {
    "TÜFE Genel Endeks - Yeni (2025=100)":  (["TP.TUKFIY2025.GENEL"], 0),
    "TÜFE Genel Endeks - Eski (2003=100)":  (["TP.FG.J0"], 0),
    "TÜFE Aylık % Değişim":                 (["TP.TUKFIY2025.GENEL", "TP.FG.J0"], 1),
    "TÜFE Yıllık % Değişim":                (["TP.TUKFIY2025.GENEL", "TP.FG.J0"], 3),
    "Yİ-ÜFE Genel Endeks (2003=100)":       (["TP.TUFE1YI.T1"], 0),
    "Yİ-ÜFE Aylık % Değişim":               (["TP.TUFE1YI.T1"], 1),
    "Yİ-ÜFE Yıllık % Değişim":              (["TP.TUFE1YI.T1"], 3),
}


def to_evds_date(d: str) -> str:
    """'YYYY-MM-DD' -> 'DD-MM-YYYY' (EVDS'in beklediği format)"""
    dt = datetime.strptime(d, "%Y-%m-%d")
    return dt.strftime("%d-%m-%Y")


def to_evds_month(y: int, m: int, day: int) -> str:
    return f"{day:02d}-{m:02d}-{y}"


class TCMBApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("TCMB EVDS Enflasyon Verisi")
        self.geometry("900x600")
        self.resizable(True, True)

        self.series_vars = {}
        self.last_rows = []       # kopyalama için görüntü satırları
        self.last_raw_rows = []   # .xlsx için ham (değer, yüzde_mi) satırları
        self.last_headers = []

        self._build_ui()

    # ------------------------------------------------------------------ UI
    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # --- API Key ---
        frm_key = ttk.LabelFrame(self, text="EVDS API Anahtarı")
        frm_key.pack(fill="x", **pad)
        self.entry_key = ttk.Entry(frm_key, width=50, show="*")
        self.entry_key.pack(side="left", padx=8, pady=6)
        self.show_key_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frm_key, text="Göster", variable=self.show_key_var,
            command=self._toggle_key_visibility
        ).pack(side="left")

        # --- Mod seçimi: Gün / Ay ---
        frm_mode = ttk.LabelFrame(self, text="Tarih Modu")
        frm_mode.pack(fill="x", **pad)
        self.mode_var = tk.StringVar(value="ay")
        ttk.Radiobutton(frm_mode, text="Gün aralığı", variable=self.mode_var,
                         value="gun", command=self._refresh_date_inputs).pack(side="left", padx=8)
        ttk.Radiobutton(frm_mode, text="Ay aralığı", variable=self.mode_var,
                         value="ay", command=self._refresh_date_inputs).pack(side="left", padx=8)

        # --- Tarih girişleri (dinamik) ---
        self.frm_dates = ttk.LabelFrame(self, text="Tarih Aralığı")
        self.frm_dates.pack(fill="x", **pad)
        self._refresh_date_inputs()

        # --- Seri seçimi ---
        frm_series = ttk.LabelFrame(self, text="Çekilecek Veriler")
        frm_series.pack(fill="x", **pad)

        col = 0
        row = 0
        for name in DEFAULT_SERIES:
            var = tk.BooleanVar(value=True)
            self.series_vars[name] = var
            ttk.Checkbutton(frm_series, text=name, variable=var).grid(
                row=row, column=col, sticky="w", padx=8, pady=2
            )
            col += 1
            if col == 2:
                col = 0
                row += 1

        # Ek seri kodu girişi
        frm_extra = ttk.Frame(frm_series)
        frm_extra.grid(row=row + 1, column=0, columnspan=2, sticky="we", padx=8, pady=(8, 4))
        ttk.Label(frm_extra, text="Ek EVDS seri kodları (virgülle ayır, örn: TP.FE.OKTG01):").pack(anchor="w")
        self.entry_extra = ttk.Entry(frm_extra, width=70)
        self.entry_extra.pack(fill="x", pady=2)

        # --- Butonlar ---
        frm_btn = ttk.Frame(self)
        frm_btn.pack(fill="x", **pad)
        ttk.Button(frm_btn, text="Bağlantıyı Test Et", command=self.test_connection).pack(side="left", padx=4)
        ttk.Button(frm_btn, text="Seri Kodlarını Doğrula", command=self.verify_series_codes).pack(side="left", padx=4)
        ttk.Button(frm_btn, text="Veriyi Getir", command=self.fetch_data).pack(side="left", padx=4)
        self.btn_copy = ttk.Button(frm_btn, text="Panoya Kopyala (Excel için)", command=self.copy_to_clipboard, state="disabled")
        self.btn_copy.pack(side="left", padx=4)
        self.btn_save_xlsx = ttk.Button(frm_btn, text="Excel Dosyası Olarak Kaydet", command=self.save_as_xlsx, state="disabled")
        self.btn_save_xlsx.pack(side="left", padx=4)

        # --- Sonuç tablosu ---
        frm_table = ttk.LabelFrame(self, text="Sonuçlar")
        frm_table.pack(fill="both", expand=True, **pad)

        self.tree = ttk.Treeview(frm_table, show="headings")
        vsb = ttk.Scrollbar(frm_table, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(frm_table, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frm_table.rowconfigure(0, weight=1)
        frm_table.columnconfigure(0, weight=1)

        # --- Durum çubuğu ---
        self.status_var = tk.StringVar(value="Hazır.")
        ttk.Label(self, textvariable=self.status_var, anchor="w").pack(fill="x", padx=8, pady=(0, 6))

    def _toggle_key_visibility(self):
        self.entry_key.config(show="" if self.show_key_var.get() else "*")

    def _refresh_date_inputs(self):
        for w in self.frm_dates.winfo_children():
            w.destroy()

        mode = self.mode_var.get()
        today = datetime.today()

        if mode == "gun":
            ttk.Label(self.frm_dates, text="Başlangıç (YYYY-AA-GG):").grid(row=0, column=0, padx=6, pady=6, sticky="e")
            self.entry_start = ttk.Entry(self.frm_dates, width=14)
            self.entry_start.insert(0, today.strftime("%Y-%m-01"))
            self.entry_start.grid(row=0, column=1, padx=6, pady=6)

            ttk.Label(self.frm_dates, text="Bitiş (YYYY-AA-GG):").grid(row=0, column=2, padx=6, pady=6, sticky="e")
            self.entry_end = ttk.Entry(self.frm_dates, width=14)
            self.entry_end.insert(0, today.strftime("%Y-%m-%d"))
            self.entry_end.grid(row=0, column=3, padx=6, pady=6)

        else:  # ay
            ttk.Label(self.frm_dates, text="Başlangıç Yılı:").grid(row=0, column=0, padx=6, pady=6, sticky="e")
            self.entry_start_year = ttk.Entry(self.frm_dates, width=8)
            self.entry_start_year.insert(0, str(today.year))
            self.entry_start_year.grid(row=0, column=1, padx=6, pady=6)

            ttk.Label(self.frm_dates, text="Başlangıç Ayı (1-12):").grid(row=0, column=2, padx=6, pady=6, sticky="e")
            self.entry_start_month = ttk.Entry(self.frm_dates, width=6)
            self.entry_start_month.insert(0, "1")
            self.entry_start_month.grid(row=0, column=3, padx=6, pady=6)

            ttk.Label(self.frm_dates, text="Bitiş Yılı:").grid(row=1, column=0, padx=6, pady=6, sticky="e")
            self.entry_end_year = ttk.Entry(self.frm_dates, width=8)
            self.entry_end_year.insert(0, str(today.year))
            self.entry_end_year.grid(row=1, column=1, padx=6, pady=6)

            ttk.Label(self.frm_dates, text="Bitiş Ayı (1-12):").grid(row=1, column=2, padx=6, pady=6, sticky="e")
            self.entry_end_month = ttk.Entry(self.frm_dates, width=6)
            self.entry_end_month.insert(0, str(today.month))
            self.entry_end_month.grid(row=1, column=3, padx=6, pady=6)

    # ------------------------------------------------------------ Yardımcı
    def _get_date_range(self):
        mode = self.mode_var.get()
        if mode == "gun":
            start = to_evds_date(self.entry_start.get().strip())
            end = to_evds_date(self.entry_end.get().strip())
        else:
            sy = int(self.entry_start_year.get().strip())
            sm = int(self.entry_start_month.get().strip())
            ey = int(self.entry_end_year.get().strip())
            em = int(self.entry_end_month.get().strip())
            start = to_evds_month(sy, sm, 1)
            end = to_evds_month(ey, em, 28)  # ay içindeki herhangi güvenli bir gün
        return start, end

    def _selected_series(self):
        """Dönüş: [(gösterim_adı, [seri_kodları], formul_no, varsayilan_mi), ...]"""
        result = []
        for name, var in self.series_vars.items():
            if var.get():
                codes, formula = DEFAULT_SERIES[name]
                result.append((name, codes, formula, True))

        extra = self.entry_extra.get().strip()
        if extra:
            for code in [c.strip() for c in extra.split(",") if c.strip()]:
                result.append((code, [code], 0, False))
        return result

    def _api_key(self):
        key = self.entry_key.get().strip()
        if not key:
            messagebox.showwarning("Eksik bilgi", "Lütfen EVDS API anahtarını gir.")
            return None
        return key

    def _call_evds(self, series_codes, formulas, start, end, key, frequency=None):
        """series_codes: liste, formulas: aynı sıradaki formül no listesi.

        ÖNEMLİ: EVDS API anahtarı URL parametresi olarak DEĞİL, HTTP request
        header'ı olarak gönderilmelidir (bkz. EVDS_WEB_SERVIS.pdf). Header'da
        gönderilmezse ya da yanlış gönderilirse EVDS 403 Forbidden döner.

        frequency: EVDS 'frequency' parametresi (5 = Aylık). Birden fazla
        seriyi tek çağrıda birleştirirken frekans belirtilmezse EVDS
        "ortak frekans" hesaplar ve bu bazen veri kaybına yol açabiliyor;
        bu yüzden bilinen aylık serilerimiz için frekansı sabit gönderiyoruz.
        """
        series_param = "-".join(series_codes)
        formulas_param = "-".join(str(f) for f in formulas)
        url = (
            f"{EVDS_BASE_URL}/series={series_param}"
            f"&startDate={start}&endDate={end}"
            f"&type=json&formulas={formulas_param}"
        )
        if frequency:
            url += f"&frequency={frequency}"
        headers = {"key": key}
        resp = requests.get(url, headers=headers, timeout=30)

        if resp.status_code == 403:
            raise RuntimeError(
                "EVDS 403 Forbidden döndürdü. API anahtarı yanlış olabilir "
                "ya da hesabın EVDS erişimi aktif olmayabilir."
            )
        resp.raise_for_status()

        try:
            return resp.json()
        except ValueError:
            raise RuntimeError(
                "EVDS'den JSON yerine beklenmeyen bir yanıt geldi "
                f"(HTTP {resp.status_code}). Yanıtın ilk 300 karakteri:\n"
                f"{resp.text[:300]}"
            )

    # ------------------------------------------------------------ Aksiyonlar
    def test_connection(self):
        key = self._api_key()
        if not key:
            return
        try:
            data = self._call_evds(["TP.FG.J0"], [0], "01-01-2024", "01-02-2024", key, frequency=5)
            if "items" in data:
                messagebox.showinfo("Başarılı", "EVDS bağlantısı ve API anahtarı çalışıyor.")
            else:
                messagebox.showwarning("Uyarı", f"Beklenmeyen yanıt:\n{json.dumps(data, ensure_ascii=False)[:500]}")
        except RuntimeError as e:
            messagebox.showerror("Hata", str(e))
        except requests.exceptions.HTTPError as e:
            messagebox.showerror("Hata", f"EVDS hata döndürdü:\n{e}\n\nYanıt: {resp_text_safe(e)}")
        except Exception as e:
            messagebox.showerror("Hata", f"Bağlantı hatası:\n{e}")

    def verify_series_codes(self):
        """EVDS'in 'serieList' meta-veri servisini kullanarak DEFAULT_SERIES
        içindeki kodların gerçekten TÜFE/Yİ-ÜFE olup olmadığını, veri
        aralığını ve frekansını doğrudan EVDS'den sorgular (bkz.
        EVDS_WEB_SERVIS.pdf, bölüm V.c). Bu, kodun doğru mu yanlış mı
        olduğunu tahmin etmek yerine kesin cevap verir.
        """
        key = self._api_key()
        if not key:
            return

        codes = sorted({code for (codes, _formula) in DEFAULT_SERIES.values() for code in codes})
        headers = {"key": key}
        lines = []

        for code in codes:
            try:
                url = f"{EVDS_BASE_URL}/serieList/type=json&code={code}"
                resp = requests.get(url, headers=headers, timeout=20)
                if resp.status_code == 403:
                    lines.append(f"{code}: 403 Forbidden (API anahtarını kontrol et)")
                    continue
                resp.raise_for_status()
                data = resp.json()
                # serieList servisi bazen doğrudan liste, bazen {"items": [...]}
                # şeklinde dönebiliyor; ikisini de destekle.
                if isinstance(data, list):
                    items = data
                else:
                    items = data.get("items", [])
                if not items:
                    lines.append(f"{code}: EVDS'de bulunamadı — bu kod muhtemelen yanlış/eski.")
                    continue

                info = items[0]

                def pick(*keys):
                    for k in keys:
                        if k in info and info[k] not in (None, ""):
                            return info[k]
                    return "?"

                name = pick("SERIE_NAME", "Serie_Name", "serie_name")
                start = pick("START_DATE", "Start_Date", "start_date")
                end = pick("END_DATE", "End_Date", "end_date")
                freq = pick("FREQUENCY_STR", "Frequency_Str", "frequency_str")

                lines.append(
                    f"{code}\n  Ad: {name}\n  Veri Aralığı: {start} → {end}\n  Frekans: {freq}"
                )
            except Exception as e:
                lines.append(f"{code}: Sorgu hatası - {e}")

        messagebox.showinfo("EVDS Seri Bilgisi", "\n\n".join(lines))

    def fetch_data(self):
        key = self._api_key()
        if not key:
            return

        selected = self._selected_series()
        if not selected:
            messagebox.showwarning("Eksik seçim", "En az bir veri serisi seçmelisin.")
            return

        try:
            start, end = self._get_date_range()
        except Exception as e:
            messagebox.showerror("Tarih hatası", f"Tarih girişlerini kontrol et:\n{e}")
            return

        self.status_var.set("Veri çekiliyor, lütfen bekleyin...")
        self.update_idletasks()

        # ÖNEMLİ: Her (kod, formül) kombinasyonunu AYRI bir API çağrısı olarak
        # gönderiyoruz (aynı kodu birden fazla formülle tek çağrıda istemek,
        # ya da farklı serileri birlikte istemek EVDS'de veri kaybına/karışmaya
        # yol açıyordu). Ayrıca bazı sütunlar (örn. TÜFE % değişim) birden
        # fazla kodun ZİNCİRLENMESİYLE oluşuyor: TCMB 2025'te TÜFE'yi yeniden
        # bazladığı için eski kod (TP.FG.J0) donmuş durumda; yeni kod
        # (TP.TUKFIY2025.GENEL) devam ediyor. Listedeki ilk kod önceliklidir;
        # bir tarihte veri vermezse sıradaki koddan tamamlanır.
        data_by_key = {}   # (isim, formula) -> {tarih: değer}
        seen_dates = set()
        all_dates = []

        try:
            for name, codes, formula, is_default in selected:
                freq = 5 if is_default else None  # 5 = Aylık (bkz. EVDS_WEB_SERVIS.pdf I.f.)
                merged = {}
                for code in codes:
                    resp = self._call_evds([code], [formula], start, end, key, frequency=freq)
                    resp_items = resp.get("items", [])

                    # ÖNEMLİ: EVDS'in formül uygulanmış (yüzde değişim vb.)
                    # alan adları dokümantasyonda net belirtilmiyor (örn.
                    # "TP_TUKFIY2025_GENEL-3" gibi formül no'lu bir sonek
                    # ekleniyor). Bunu tahmin etmek yerine, yanıttaki
                    # "Tarih"/"UNIXTIME" dışında kalan tek alanı otomatik
                    # tespit ediyoruz.
                    data_field = None
                    if resp_items:
                        for k in resp_items[0].keys():
                            if k not in ("Tarih", "UNIXTIME"):
                                data_field = k
                                break

                    for row in resp_items:
                        tarih = row.get("Tarih", "")
                        if tarih not in seen_dates:
                            seen_dates.add(tarih)
                            all_dates.append(tarih)
                        val = row.get(data_field) if data_field else None
                        # Zincirleme: bu tarih için değer henüz yoksa ekle.
                        # Liste sırasına göre ilk kod önceliklidir.
                        if val is not None and tarih not in merged:
                            merged[tarih] = val
                data_by_key[(name, formula)] = merged
        except RuntimeError as e:
            messagebox.showerror("EVDS Hatası", str(e))
            self.status_var.set("Hata oluştu.")
            return
        except requests.exceptions.HTTPError as e:
            messagebox.showerror("EVDS Hatası", f"İstek reddedildi. Seri kodlarını ve tarihleri kontrol et.\n\n{e}")
            self.status_var.set("Hata oluştu.")
            return
        except Exception as e:
            messagebox.showerror("Hata", f"Veri çekilirken hata oluştu:\n{e}")
            self.status_var.set("Hata oluştu.")
            return

        if not all_dates:
            messagebox.showwarning(
                "Boş sonuç",
                "EVDS'den veri dönmedi.\n\n"
                "Not: TÜFE/ÜFE gibi veriler AYLIK yayınlanır. 'Gün aralığı' "
                "modunda çok dar bir tarih aralığı seçtiysen (örn. sadece "
                "birkaç gün), o aralığa hiçbir aylık veri noktası düşmeyebilir. "
                "'Ay aralığı' modunu kullanman daha güvenilir sonuç verir."
            )
            self.status_var.set("Boş sonuç.")
            return

        def _sort_key(tarih):
            # "2026-1" gibi tarihleri doğru kronolojik sıraya koymak için
            try:
                y, m = tarih.split("-")
                return (int(y), int(m))
            except Exception:
                return (0, 0)

        all_dates.sort(key=_sort_key)

        self._populate_table(all_dates, selected, data_by_key)
        self.status_var.set(f"{len(all_dates)} satır veri getirildi.")
        self.btn_copy.config(state="normal")
        self.btn_save_xlsx.config(state="normal")

    # Yüzde değişim ifade eden formül numaraları (EVDS_WEB_SERVIS.pdf, I.e.)
    PERCENT_FORMULAS = {1, 3, 5}

    def _format_display(self, val, is_percent):
        """Ekranda (Treeview) ve pano kopyalamada gösterilecek metin."""
        if val is None or val == "":
            return ""
        try:
            f = float(val)
        except (TypeError, ValueError):
            return str(val)
        suffix = "%" if is_percent else ""
        return f"{f:.2f}{suffix}"

    def _populate_table(self, dates, selected, data_by_key):
        headers = ["Tarih"] + [name for (name, _, _, _) in selected]
        self.last_headers = headers

        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = headers
        for h in headers:
            self.tree.heading(h, text=h)
            self.tree.column(h, width=150, anchor="center")

        display_rows = []   # Treeview + pano kopyalama için metin satırları
        raw_rows = []        # .xlsx için ham (sayı, yüzde_mi) satırları

        for tarih in dates:
            disp_row = [tarih]
            raw_row = [(tarih, False)]
            for (name, codes, formula, is_default) in selected:
                val = data_by_key.get((name, formula), {}).get(tarih)
                is_percent = formula in self.PERCENT_FORMULAS
                disp_row.append(self._format_display(val, is_percent))
                try:
                    numeric = float(val) if val not in (None, "") else None
                except (TypeError, ValueError):
                    numeric = None
                raw_row.append((numeric, is_percent))
            display_rows.append(disp_row)
            raw_rows.append(raw_row)
            self.tree.insert("", "end", values=disp_row)

        self.last_rows = display_rows
        self.last_raw_rows = raw_rows

    def copy_to_clipboard(self):
        if not self.last_rows:
            return
        lines = ["\t".join(self.last_headers)]
        for row in self.last_rows:
            lines.append("\t".join(str(v) for v in row))
        text = "\n".join(lines)

        self.clipboard_clear()
        self.clipboard_append(text)
        self.update()  # panoyu güncel tut
        messagebox.showinfo(
            "Kopyalandı",
            "Veri panoya kopyalandı, Excel'e yapıştırabilirsin (Ctrl+V).\n\n"
            "Not: Bilgisayarının bölgesel ayarlarına göre yüzde/ondalık "
            "gösterimi farklı görünebilir. Sorun yaşarsan 'Excel Dosyası "
            "Olarak Kaydet' butonunu kullan — bu, format sorunlarından "
            "tamamen bağımsız çalışır."
        )

    def save_as_xlsx(self):
        if not getattr(self, "last_raw_rows", None):
            return

        try:
            import openpyxl
        except ImportError:
            messagebox.showerror(
                "Eksik kütüphane",
                "Bu özellik için 'openpyxl' kütüphanesi gerekiyor.\n"
                "Kurmak için: pip install openpyxl"
            )
            return

        from tkinter import filedialog
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
            title="Excel dosyası olarak kaydet",
            initialfile="tcmb_enflasyon_verisi.xlsx",
        )
        if not path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Enflasyon Verisi"

        ws.append(self.last_headers)
        for cell in ws[1]:
            cell.font = openpyxl.styles.Font(bold=True)

        for row in self.last_raw_rows:
            ws.append([v for (v, _) in row])

        # Sayı formatlarını uygula: yüzde sütunlarına Excel'in kendi "%"
        # formatını, düzey sütunlarına normal sayı formatını veriyoruz.
        # Bu şekilde format dosyanın içinde saklanır; hangi bilgisayarda
        # açılırsa açılsın (virgüllü/noktalı fark etmeksizin) doğru görünür.
        n_cols = len(self.last_headers)
        for row_idx in range(2, ws.max_row + 1):
            raw_row = self.last_raw_rows[row_idx - 2]
            for col_idx in range(2, n_cols + 1):
                value, is_percent = raw_row[col_idx - 1]
                cell = ws.cell(row=row_idx, column=col_idx)
                if value is None:
                    cell.value = None
                    continue
                if is_percent:
                    cell.value = value / 100.0   # 3.72 -> 0.0372, hücre "%" formatlı
                    cell.number_format = '0.00%'
                else:
                    cell.value = value
                    cell.number_format = '#,##0.00'

        # Sütun genişliklerini başlığa göre ayarla
        for col_idx, header in enumerate(self.last_headers, start=1):
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = max(14, len(header) + 2)

        try:
            wb.save(path)
        except Exception as e:
            messagebox.showerror("Kaydetme hatası", f"Dosya kaydedilemedi:\n{e}")
            return

        messagebox.showinfo("Kaydedildi", f"Excel dosyası kaydedildi:\n{path}")


def resp_text_safe(e):
    try:
        return e.response.text[:500]
    except Exception:
        return "(yanıt okunamadı)"


if __name__ == "__main__":
    app = TCMBApp()
    app.mainloop()
