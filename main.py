import sys
from docx import Document
from PyQt5.QtWidgets import QTreeWidget, QTreeWidgetItem
from openpyxl import Workbook
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QPushButton, QLabel,
    QLineEdit, QSpinBox, QListWidget, QStackedWidget, QComboBox, QFileDialog,
    QMessageBox, QTableWidget, QTableWidgetItem, QHBoxLayout
)
from PyQt5.QtPrintSupport import QPrinter, QPrintDialog
from PyQt5.QtGui import QTextDocument
from openpyxl import load_workbook


class Atolye:
    def __init__(self, ad, lider, kontenjan):
        self.ad = ad
        self.lider = lider
        self.kontenjan = kontenjan
        self.kalan = kontenjan
        self.ogrenciler = []


class Ogrenci:
    def __init__(self, ad, tercihler):
        self.ad = ad
        self.tercihler = tercihler
        self.yerlesilen = None


class AtolyeApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Atölye Yerleştirme Sistemi")
        self.setFixedSize(800, 600)

        self.atolyeler = []
        self.ogrenciler = []

        self.stack = QStackedWidget()

        # Sayfalar
        self.sayfa_ana = self.ana_sayfa()
        self.sayfa_atolye = self.atolye_ekle_sayfasi()
        self.sayfa_ogrenci = self.ogrenci_tercih_sayfasi()
        self.sayfa_sonuc = self.sonuc_sayfasi()
        self.sayfa_sil = self.atolye_sil_sayfasi()
        self.sayfa_duzenle = self.atolye_duzenle_sayfasi()

        self.stack.addWidget(self.sayfa_ana)
        self.stack.addWidget(self.sayfa_atolye)
        self.stack.addWidget(self.sayfa_ogrenci)
        self.stack.addWidget(self.sayfa_sonuc)
        self.stack.addWidget(self.sayfa_sil)
        self.stack.addWidget(self.sayfa_duzenle)

        layout = QVBoxLayout()
        layout.addWidget(self.stack)
        self.setLayout(layout)
        
    def ana_sayfa(self):
        sayfa = QWidget()
        layout = QVBoxLayout()

        btn1 = QPushButton("Atölye Ekle")
        btn2 = QPushButton("Öğrenci Tercih Girişi")
        btn3 = QPushButton("Yerleştirmeyi Başlat")
        btn4 = QPushButton("Sonuçları Gör")
        btn5 = QPushButton("Atölye Sil")
        btn6 = QPushButton("Atölye Düzenle")

        for btn in [btn1, btn5, btn6, btn2, btn3, btn4]:
            btn.setFixedHeight(80)
            btn.setStyleSheet("font-size: 16px;")
            layout.addWidget(btn)

        btn1.clicked.connect(lambda: self.stack.setCurrentWidget(self.sayfa_atolye))
        btn2.clicked.connect(lambda: self.stack.setCurrentWidget(self.sayfa_ogrenci))
        btn3.clicked.connect(self.yerlestir)
        btn4.clicked.connect(lambda: self.stack.setCurrentWidget(self.sayfa_sonuc))
        btn5.clicked.connect(self.goto_sil_sayfasi)
        btn6.clicked.connect(self.goto_duzenle_sayfasi)


        sayfa.setLayout(layout)
        return sayfa
    
    def goto_sil_sayfasi(self):
        self.guncelle_sil_duzenle_combolari()
        self.stack.setCurrentWidget(self.sayfa_sil)

    def goto_duzenle_sayfasi(self):
        self.guncelle_sil_duzenle_combolari()
        self.stack.setCurrentWidget(self.sayfa_duzenle)

    def atolye_ekle_sayfasi(self):
        sayfa = QWidget()
        layout = QVBoxLayout()

        self.atolye_ad = QLineEdit()
        self.atolye_ad.setPlaceholderText("Atölye Adı")
        self.atolye_lider = QLineEdit()
        self.atolye_lider.setPlaceholderText("Atölyelist")
        self.atolye_kontenjan = QSpinBox()
        self.atolye_kontenjan.setRange(1, 100)

        self.atolye_liste = QListWidget()

        ekle_btn = QPushButton("Atölyeyi Ekle")
        ekle_btn.clicked.connect(self.atolye_ekle)

        layout.addWidget(self.atolye_ad)
        layout.addWidget(self.atolye_lider)
        layout.addWidget(self.atolye_kontenjan)
        layout.addWidget(ekle_btn)
        layout.addWidget(QLabel("Eklenen Atölyeler:"))
        layout.addWidget(self.atolye_liste)

        geri_btn = QPushButton("Geri Dön")
        geri_btn.clicked.connect(lambda: self.stack.setCurrentIndex(0))
        layout.addWidget(geri_btn)

        sayfa.setLayout(layout)
        return sayfa

    def atolye_ekle(self):
        ad = self.atolye_ad.text()
        lider = self.atolye_lider.text()
        kontenjan = self.atolye_kontenjan.value()

        if ad and lider:
            atolye = Atolye(ad, lider, kontenjan)
            self.atolyeler.append(atolye)
            self.atolye_liste.addItem(f"{ad} - {lider} - {kontenjan} kişilik")

            for combo in self.tercih_kutulari:
                if combo.findText("<boş>") == -1:
                    combo.insertItem(0, "<boş>")
                if combo.findText(ad) == -1:
                    combo.addItem(ad)

            self.atolye_ad.clear()
            self.atolye_lider.clear()
        else:
            QMessageBox.warning(self, "Eksik Bilgi", "Lütfen tüm alanları doldurun.")

    def ogrenci_tercih_sayfasi(self):
        sayfa = QWidget()
        layout = QVBoxLayout()

        self.ogrenci_ad_combo = QComboBox()
        self.ogrenci_ad_combo.setEditable(True)
        layout.addWidget(QLabel("Öğrenci Adı:"))
        layout.addWidget(self.ogrenci_ad_combo)

        self.tercih_kutulari = []
        for i in range(5):
            combo = QComboBox()
            combo.addItem("<boş>")
            layout.addWidget(QLabel(f"{i+1}. Tercih:"))
            layout.addWidget(combo)
            self.tercih_kutulari.append(combo)

        kaydet_btn = QPushButton("Tercihleri Kaydet")
        kaydet_btn.clicked.connect(self.ogrenci_ekle)
        layout.addWidget(kaydet_btn)

        excel_btn = QPushButton("Excel'den Öğrenci Yükle")
        excel_btn.clicked.connect(self.excelden_ogrenci_yukle)
        layout.addWidget(excel_btn)

        self.ogrenci_liste = QListWidget()
        layout.addWidget(self.ogrenci_liste)

        geri_btn = QPushButton("Geri Dön")
        geri_btn.clicked.connect(lambda: self.stack.setCurrentIndex(0))
        layout.addWidget(geri_btn)

        sayfa.setLayout(layout)
        return sayfa
    
    def ogrenci_ekle(self):
        ad = self.ogrenci_ad_combo.currentText().strip()
        if not ad:
            QMessageBox.warning(self, "Hata", "Öğrenci adı boş olamaz.")
            return

        if any(ad == a.lider for a in self.atolyeler):
            QMessageBox.information(self, "Bilgilendirme", f"{ad} bir atölyelist olduğu için tercih yapmadı.")
            ogrenci = next((o for o in self.ogrenciler if o.ad == ad), None)
            if not ogrenci:
                ogrenci = Ogrenci(ad, [])
                self.ogrenciler.append(ogrenci)
            self.ogrenci_liste.addItem(f"{ad}: Atölyelist olduğu için tercih yapmadı")
            return

        tercihler = []
        for combo in self.tercih_kutulari:
            secim = combo.currentText()
            if secim != "<boş>" and secim not in tercihler:
                tercihler.append(secim)

        ogrenci = next((o for o in self.ogrenciler if o.ad == ad), None)
        if ogrenci:
            ogrenci.tercihler = tercihler
        else:
            ogrenci = Ogrenci(ad, tercihler)
            self.ogrenciler.append(ogrenci)
            self.ogrenci_ad_combo.addItem(ad)

        if tercihler:
            self.ogrenci_liste.addItem(f"{ad}: {', '.join(tercihler)}")
        else:
            self.ogrenci_liste.addItem(f"{ad}: Tercih belirtilmedi")
        self.ogrenci_ad_combo.setCurrentText("")
        index = self.ogrenci_ad_combo.findText(ad)
        if index != -1:
            self.ogrenci_ad_combo.removeItem(index)
            
        # Tüm tercih combobox'larını "<boş>" ile sıfırla
        for combo in self.tercih_kutulari:
            index_bos = combo.findText("<boş>")
            if index_bos != -1:
                combo.setCurrentIndex(index_bos)
            else:
                combo.setCurrentIndex(0)  # Varsayılan olarak ilk eleman

    def excelden_ogrenci_yukle(self):
        dosya_yolu, _ = QFileDialog.getOpenFileName(self, "Excel Dosyasını Seç", "", "Excel Files (*.xlsx)")
        if not dosya_yolu:
            return

        try:
            wb = load_workbook(dosya_yolu)
            sheet = wb.active
            for row in sheet.iter_rows(min_row=2, values_only=True):
                ad = row[0]
                if ad and all(o.ad != ad for o in self.ogrenciler):
                    ogr = Ogrenci(ad, [])
                    self.ogrenciler.append(ogr)
                    self.ogrenci_ad_combo.addItem(ad)
                    self.ogrenci_liste.addItem(f"{ad}: Tercih girilmedi")
        except Exception as e:
            QMessageBox.critical(self, "Yükleme Hatası", f"Excel dosyası okunamadı: {e}")

    def yerlestir(self):
        for atolye in self.atolyeler:
            atolye.kalan = atolye.kontenjan
            atolye.ogrenciler = []

        for ogrenci in self.ogrenciler:
            if any(ogrenci.ad == a.lider for a in self.atolyeler):
                ogrenci.yerlesilen = next((a.ad + " Atölyesi (Atölyelisti)" for a in self.atolyeler if a.lider == ogrenci.ad), None)
                continue

            for tercih in ogrenci.tercihler:
                atolye = next((a for a in self.atolyeler if a.ad == tercih), None)
                if atolye and atolye.kalan > 0:
                    atolye.ogrenciler.append(ogrenci.ad)
                    atolye.kalan -= 1
                    ogrenci.yerlesilen = atolye.ad
                    break

        self.guncelle_sonuc_tablosu()
        self.stack.setCurrentWidget(self.sayfa_sonuc)
        
    
    def kaydet_word(self):
        doc = Document()
        doc.add_heading('Atölye Yerleştirme Sonuçları', 0)

        for atolye in self.atolyeler:
            doc.add_heading(atolye.ad, level=1)
            doc.add_paragraph(f'Atölyelist: {atolye.lider}')
            doc.add_paragraph(f'Kontenjan: {atolye.kontenjan}')
            doc.add_paragraph(f'Kalan Kontenjan: {atolye.kalan}')
            doc.add_paragraph('Yerleşen Öğrenciler:')

            if atolye.ogrenciler:
                for ogr in atolye.ogrenciler:
                    doc.add_paragraph(ogr, style='List Bullet')
            else:
                doc.add_paragraph("Öğrenci yok")

            doc.add_paragraph('')

        yerlesemeyenler = [o.ad for o in self.ogrenciler if not o.yerlesilen]
        if yerlesemeyenler:
            doc.add_heading("Yerleşemeyen Öğrenciler", level=1)
            for ogr in yerlesemeyenler:
                doc.add_paragraph(ogr, style='List Bullet')

        dosya_yolu, _ = QFileDialog.getSaveFileName(self, "Word Olarak Kaydet", "", "Word Dosyası (*.docx)")
        if dosya_yolu:
            doc.save(dosya_yolu)
            QMessageBox.information(self, "Başarılı", f"Word dosyası kaydedildi:\n{dosya_yolu}")
        
    def sonuc_sayfasi(self):
        sayfa = QWidget()
        layout = QVBoxLayout()

        self.tree_sonuc = QTreeWidget()
        self.tree_sonuc.setColumnCount(2)
        self.tree_sonuc.setHeaderLabels(["Atölye / Öğrenci", "Bilgi"])
        layout.addWidget(self.tree_sonuc)

        word_btn = QPushButton("Word Olarak Kaydet")
        word_btn.clicked.connect(self.kaydet_word)
        layout.addWidget(word_btn)

        geri_btn = QPushButton("Geri Dön")
        geri_btn.clicked.connect(lambda: self.stack.setCurrentIndex(0))
        layout.addWidget(geri_btn)

        sayfa.setLayout(layout)
        return sayfa

    def guncelle_sonuc_tablosu(self):
        self.tree_sonuc.clear()

        for atolye in self.atolyeler:
            atolye_item = QTreeWidgetItem([atolye.ad, f"Atölyelist: {atolye.lider} | Kontenjan: {atolye.kontenjan} | Kalan: {atolye.kalan}"])
            self.tree_sonuc.addTopLevelItem(atolye_item)
            if atolye.ogrenciler:
                for ogr in atolye.ogrenciler:
                    ogr_item = QTreeWidgetItem([ogr, ""])
                    atolye_item.addChild(ogr_item)
            else:
                ogr_item = QTreeWidgetItem(["(Öğrenci yok)", ""])
                atolye_item.addChild(ogr_item)

        # Ayrıca yerleşemeyen öğrencileri de ekleyelim
        yerlesemeyenler = [o.ad for o in self.ogrenciler if not o.yerlesilen]
        if yerlesemeyenler:
            y_item = QTreeWidgetItem(["Yerleşemeyen Öğrenciler", ""])
            self.tree_sonuc.addTopLevelItem(y_item)
            for ogr in yerlesemeyenler:
                ogr_item = QTreeWidgetItem([ogr, ""])
                y_item.addChild(ogr_item)
                
    def tree_yazdir(self):
        printer = QPrinter(QPrinter.HighResolution)
        dialog = QPrintDialog(printer, self)
        if dialog.exec_() == QPrintDialog.Accepted:
            html = "<h2>Atölye Yerleştirme Sonuçları</h2>"

            for i in range(self.tree_sonuc.topLevelItemCount()):
                atolye_item = self.tree_sonuc.topLevelItem(i)
                html += f"<h3>{atolye_item.text(0)}</h3>"
                html += f"<p>{atolye_item.text(1)}</p>"
                html += "<ul>"
                for j in range(atolye_item.childCount()):
                    ogr_item = atolye_item.child(j)
                    html += f"<li>{ogr_item.text(0)}</li>"
                html += "</ul>"

            doc = QTextDocument()
            doc.setHtml(html)
            doc.print_(printer)

    def tablo_yazdir(self):
        printer = QPrinter(QPrinter.HighResolution)
        dialog = QPrintDialog(printer, self)
        if dialog.exec_() == QPrintDialog.Accepted:
            html = "<h2>Atölye Yerleştirme Sonuçları</h2>"
            html += "<table border='1' cellspacing='0' cellpadding='4'>"
            html += "<tr><th>Öğrenci</th><th>Yerleştiği Atölye</th></tr>"

            for row in range(self.tablo.rowCount()):
                ogr = self.tablo.item(row, 0).text()
                durum = self.tablo.item(row, 1).text()
                html += f"<tr><td>{ogr}</td><td>{durum}</td></tr>"

            html += "</table>"
            doc = QTextDocument()
            doc.setHtml(html)
            doc.print_(printer)
    
    def atolye_sil_sayfasi(self):
        sayfa = QWidget()
        layout = QVBoxLayout()

        layout.addWidget(QLabel("Silmek istediğiniz atölyeyi seçin:"))

        self.sil_combo = QComboBox()
        layout.addWidget(self.sil_combo)

        sil_btn = QPushButton("Seçilen Atölyeyi Sil")
        sil_btn.clicked.connect(self.atolye_sil)
        layout.addWidget(sil_btn)

        geri_btn = QPushButton("Geri Dön")
        geri_btn.clicked.connect(lambda: self.stack.setCurrentIndex(0))
        layout.addWidget(geri_btn)

        sayfa.setLayout(layout)
        return sayfa

    def atolye_sil(self):
        ad = self.sil_combo.currentText()
        if not ad:
            return

        # Atölyeyi listeden kaldır
        self.atolyeler = [a for a in self.atolyeler if a.ad != ad]

        # Öğrenci tercihlerinden sil
        for combo in self.tercih_kutulari:
            index = combo.findText(ad)
            if index != -1:
                combo.removeItem(index)

        # Listeyi güncelle
        self.atolye_liste.clear()
        for a in self.atolyeler:
            self.atolye_liste.addItem(f"{a.ad} - {a.lider} - {a.kontenjan} kişilik")

        self.guncelle_sil_duzenle_combolari()

    def atolye_duzenle_sayfasi(self):
        sayfa = QWidget()
        layout = QVBoxLayout()

        layout.addWidget(QLabel("Düzenlenecek Atölyeyi Seçin:"))

        self.duzenle_combo = QComboBox()
        layout.addWidget(self.duzenle_combo)

        self.yeni_ad = QLineEdit()
        self.yeni_ad.setPlaceholderText("Yeni Atölye Adı")
        layout.addWidget(self.yeni_ad)

        self.yeni_lider = QLineEdit()
        self.yeni_lider.setPlaceholderText("Yeni Atölyelist Adı")
        layout.addWidget(self.yeni_lider)

        self.yeni_kontenjan = QSpinBox()
        self.yeni_kontenjan.setRange(1, 100)
        layout.addWidget(self.yeni_kontenjan)

        kaydet_btn = QPushButton("Değişiklikleri Kaydet")
        kaydet_btn.clicked.connect(self.atolye_duzenle)
        layout.addWidget(kaydet_btn)

        geri_btn = QPushButton("Geri Dön")
        geri_btn.clicked.connect(lambda: self.stack.setCurrentIndex(0))
        layout.addWidget(geri_btn)

        sayfa.setLayout(layout)
        return sayfa

    def atolye_duzenle(self):
        eski_ad = self.duzenle_combo.currentText()
        yeni_ad = self.yeni_ad.text().strip()
        yeni_lider = self.yeni_lider.text().strip()
        yeni_kontenjan = self.yeni_kontenjan.value()

        if not yeni_ad or not yeni_lider:
            QMessageBox.warning(self, "Eksik Bilgi", "Tüm alanları doldurun.")
            return

        for a in self.atolyeler:
            if a.ad == eski_ad:
                a.ad = yeni_ad
                a.lider = yeni_lider
                a.kontenjan = yeni_kontenjan
                break

        # Tercih kutularında güncelle
        for combo in self.tercih_kutulari:
            for i in range(combo.count()):
                if combo.itemText(i) == eski_ad:
                    combo.setItemText(i, yeni_ad)

        # Listeyi güncelle
        self.atolye_liste.clear()
        for a in self.atolyeler:
            self.atolye_liste.addItem(f"{a.ad} - {a.lider} - {a.kontenjan} kişilik")

        self.guncelle_sil_duzenle_combolari()
        self.yeni_ad.clear()
        self.yeni_lider.clear()

    def guncelle_sil_duzenle_combolari(self):
        self.sil_combo.clear()
        self.duzenle_combo.clear()
        for a in self.atolyeler:
            self.sil_combo.addItem(a.ad)
            self.duzenle_combo.addItem(a.ad)

    def showEvent(self, event):
        self.guncelle_sil_duzenle_combolari()

if __name__ == '__main__':
    app = QApplication(sys.argv)
    pencere = AtolyeApp()
    pencere.show()
    sys.exit(app.exec_())
