import os
import requests
import openpyxl
from datetime import datetime, timedelta
from Bio import Entrez
from fpdf import FPDF
import re
import time
import zipfile
from urllib.parse import urljoin
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup
import signal
import sys

class PubMedDownloader:
    def __init__(self, email, max_results, species_filter=""):
        Entrez.email = email
        self.max_results = max_results
        self.species_filter = species_filter.lower()
        self.exclude_words = []
        self.exclude_countries = []
        self.log_data = []
        self.driver = None

    def read_excel_column(self, excel_path):
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        return [str(cell.value).strip() for cell in ws['A'] if cell.value]

    def set_exclude_words(self, exclude_list):
        self.exclude_words = [w.lower() for w in exclude_list]
    
    def set_exclude_countries(self, countries_str):
        """Hariç tutulacak ülkeleri ayarla"""
        if countries_str.strip():
            self.exclude_countries = [c.strip().lower() for c in countries_str.split(",")]
        else:
            self.exclude_countries = []

    def check_affiliations_for_excluded_countries(self, affiliations_list):
        """
        Affiliation listesinde hariç tutulan ülke var mı kontrol et.
        Varsa True döner (makale atlanmalı)
        """
        if not self.exclude_countries or not affiliations_list:
            return False
        
        affiliations_text = " ".join(affiliations_list).lower()
        
        for country in self.exclude_countries:
            if country in affiliations_text:
                return True
        
        return False

    def build_search_term(self, query, start_date, end_date, article_types="", country_filter=""):
        """
        ARTIK exclude_countries parametresini KALDIRDIK.
        Ülke filtrelemesi Python tarafında yapılacak.
        """
        article_type_filters = ""
        if article_types.strip():
            types_list = article_types.split(",")
            type_queries = [f'"{atype.strip()}"[ptyp]' for atype in types_list]
            article_type_filters = " AND (" + " OR ".join(type_queries) + ")"

        country_query = ""
        if country_filter.strip():
            countries = country_filter.split(",")
            country_parts = [f'"{c.strip()}"[Affiliation]' for c in countries]
            country_query = " AND (" + " OR ".join(country_parts) + ")"

        species_filter = ""
        if self.species_filter == "humans":
            species_filter = ' AND "humans"[MeSH Terms]'
        elif self.species_filter == "other animals":
            species_filter = ' AND ("animals"[MeSH Terms] NOT "humans"[MeSH Terms])'

        search_term = (
            f'{query}[Title/Abstract]'
            f' AND ("{start_date}"[PDAT] : "{end_date}"[PDAT])'
            f'{article_type_filters}'
            f'{country_query}'
            f'{species_filter}'
        )
        return search_term

    def clean_text(self, text):
        if not text:
            return ""
        soup = BeautifulSoup(text, 'html.parser')
        text = soup.get_text(separator=" ")
        text = re.sub(r'\s+', ' ', text).strip()
        return text.replace('\n', ' ').replace('\r', ' ').strip()

    def save_abstract_pdf(self, title, abstract, authors, affiliations, pmid, doi, folder, index):
        if not os.path.exists(folder):
            os.makedirs(folder, exist_ok=True)

        save_path = os.path.join(folder, f"abstract_{index}.pdf")
        if os.path.exists(save_path):
            return

        pdf = FPDF()
        pdf.add_page()

        font_path = 'dejavu-fonts-ttf-2.37/ttf/DejaVuSans.ttf' 
        if not os.path.exists(font_path):
             pdf.set_font("Arial", size=12)
             print("Uyarı: DejaVu fontu bulunamadı, Arial kullanılıyor.")
        else:
            pdf.add_font('DejaVu', '', font_path, uni=True)
            pdf.set_font('DejaVu', '', 12)
        
        pdf.set_font_size(14)
        pdf.multi_cell(0, 10, f"Title: {title}")
        pdf.ln(5)

        pdf.set_font_size(12)
        pdf.multi_cell(0, 10, f"Authors: {', '.join(authors)}")
        pdf.ln(5)

        if affiliations:
            pdf.set_font_size(10)
            pdf.multi_cell(0, 8, "Affiliations:")
            pdf.multi_cell(0, 6, affiliations) 
            pdf.ln(5)

        pdf.set_font_size(10)
        pdf.set_text_color(0, 0, 0) 
        pdf.write(8, f"PMID: {pmid}")
        pdf.write(8, "   ")

        if doi:
            doi_link = f"https://doi.org/{doi}"
            pdf.write(8, "DOI: ") 
            pdf.set_text_color(0, 0, 255)
            pdf.write(8, doi, link=doi_link) 
            pdf.set_text_color(0, 0, 0)

        pdf.ln(12) 

        pdf.set_font_size(11)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 10, f"Abstract:\n{abstract}")

        pdf.output(save_path)
        print(f"Özet PDF kaydedildi: {save_path}")

    def get_pmc_pdf_link_selenium(self, pmc_article_url, headless=True):
        chrome_options = Options()
        if headless:
            chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--window-size=1920,1080")

        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=chrome_options)

        try:
            driver.get(pmc_article_url.rstrip("/") + "/pdf/")
            current_url = driver.current_url

            if current_url.endswith(".pdf") or "pdf" in current_url:
                print("Selenium ile PDF bulundu:", current_url)
                return current_url
            else:
                print("Selenium PDF linki bulamadı:", current_url)
                return None
        except Exception as e:
            print(f"[HATA][Selenium] PDF link alınamadı: {e}")
            return None
        finally:
            driver.quit()

    def download_pdf_with_selenium(self, pdf_url, save_path, headless=True):
        if os.path.exists(save_path):
            print(f"Zaten mevcut, atlandı: {save_path}")
            return

        chrome_options = Options()
        prefs = {
            "download.default_directory": os.path.abspath(os.path.dirname(save_path)),
            "plugins.always_open_pdf_externally": True,
            "download.prompt_for_download": False
        }
        chrome_options.add_experimental_option("prefs", prefs)
        if headless:
            chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--window-size=1920,1080")

        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=chrome_options)

        try:
            driver.get(pdf_url)
            print(" PDF indiriliyor:", pdf_url)
            file_name = os.path.basename(pdf_url)
            target_path = os.path.join(os.path.dirname(save_path), file_name)
            for _ in range(30):
                if os.path.exists(target_path):
                    os.rename(target_path, save_path)
                    print(f" Selenium ile PDF indirildi: {save_path}")
                    return
                time.sleep(1)
            print(" PDF dosyası zamanında inmedi:", pdf_url)
        except Exception as e:
            print(f"[HATA][Selenium ile PDF indirilemedi] {pdf_url} - {e}")
        finally:
            driver.quit()

    def process_article(self, pmc_url, folder, index, substance_name):
        if pmc_url and pmc_url != "Yok":
            pdf_link = self.get_pmc_pdf_link_selenium(pmc_url)
            print("Selenium ile PDF linki:", pdf_link)
            if pdf_link:
                save_path = os.path.join(folder, f"fulltext_{index}.pdf")
                self.download_pdf_with_selenium(pdf_link, save_path)
                return True
            else:
                print(f"[PMC PDF Linki bulunamadı] {pmc_url}")
        else:
            print(f"[PMC PDF Yok] {substance_name} için PMC linki yok.")
        return False

    def zip_folder(self, folder_path):
        zip_path = f"{folder_path}.zip"
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for root, _, files in os.walk(folder_path):
                for file in files:
                    full_path = os.path.join(root, file)
                    arcname = os.path.relpath(full_path, folder_path)
                    zipf.write(full_path, arcname)
        print(f" Klasör ziplendi: {zip_path}")

    def save_log_excel(self):
        log_path = os.path.join(os.getcwd(), "pubmed_TR_download_log.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Etken Madde", "Toplam Makale", "Türkiye Hariç Tutulan", "Durum"])
        for row in self.log_data:
            ws.append(row)
        wb.save(log_path)
        print(f"Log dosyası kaydedildi: {log_path}")
        
    def shutdown(self):
        if self.driver is not None:
            try:
                print("[Temizlik] Selenium kapatılıyor...")
                self.driver.quit()
            except Exception as e:
                print(f"[Shutdown Hatası] {e}")    

    def run(self, excel_path, exclude_excel_path, article_types="", country_filter="", exclude_countries="", start_date=None, end_date=None):    
        active_substances = self.read_excel_column(excel_path)
        exclude_words = self.read_excel_column(exclude_excel_path)
        self.set_exclude_words(exclude_words)
        self.set_exclude_countries(exclude_countries)

        if not end_date:
            end_date = datetime.today()
        if not start_date:
            start_date = end_date - timedelta(days=7) 

        start_str = start_date.strftime("%Y/%m/%d")
        end_str = end_date.strftime("%Y/%m/%d")
        
        base_download_folder = os.path.join(os.getcwd(), "pubmed-TR-dergiler")
        os.makedirs(base_download_folder, exist_ok=True)

        for substance in active_substances:
            print(f"\n{'='*60}")
            print(f"[İşleniyor] {substance}")
            print(f"{'='*60}")
            try:
                # ARTIK exclude_countries PubMed sorgusuna GİTMİYOR
                search_term = self.build_search_term(
                    query=substance, 
                    start_date=start_str, 
                    end_date=end_str, 
                    article_types=article_types, 
                    country_filter=country_filter
                )
                
                print(f"   -> PubMed Sorgusu: {search_term}")
                
                retstart = 0
                filtered_results = []
                seen_pmids = set()
                batch_size = 50
                pdf_count = 0
                turkey_excluded_count = 0

                temp_folder = os.path.join(base_download_folder, substance)
                download_folder_created = False

                while len(filtered_results) < self.max_results:
                    handle = Entrez.esearch(
                        db="pubmed",
                        term=search_term,
                        retmax=batch_size,
                        retstart=retstart
                    )
                    search_results = Entrez.read(handle)
                    handle.close()

                    id_list = search_results.get("IdList", [])
                    if not id_list:
                        break

                    fetch_handle = Entrez.efetch(
                        db="pubmed",
                        id=",".join(id_list),
                        rettype="xml",
                        retmode="text"
                    )
                    records = Entrez.read(fetch_handle)
                    fetch_handle.close()

                    for index, article in enumerate(records.get("PubmedArticle", []), start=retstart + 1):
                        if len(filtered_results) >= self.max_results:
                            break

                        pmid = article['MedlineCitation']['PMID']
                        if pmid in seen_pmids:
                            continue
                        
                        article_title = self.clean_text(article['MedlineCitation']['Article'].get('ArticleTitle', 'Başlık yok'))
                        abstract_texts = article['MedlineCitation']['Article'].get('Abstract', {}).get('AbstractText', [''])
                        abstract_full = self.clean_text(" ".join(str(txt) for txt in abstract_texts))

                        # Exclude words kontrolü
                        if any(ex_kw in article_title.lower() or ex_kw in abstract_full.lower() for ex_kw in self.exclude_words):
                            continue

                        # Yazarlar ve Affiliations
                        authors_list = article['MedlineCitation']['Article'].get('AuthorList', [])
                        author_names = []
                        affiliations_list = []
                        
                        for author in authors_list:
                            if 'ForeName' in author and 'LastName' in author:
                                author_names.append(f"{author['ForeName']} {author['LastName']}")
                            if 'AffiliationInfo' in author:
                                for aff_info in author['AffiliationInfo']:
                                    aff_text = aff_info.get('Affiliation', '').strip()
                                    if aff_text and aff_text not in affiliations_list:
                                        affiliations_list.append(aff_text)

                        # *** YENİ: TÜRKİYE KONTROLÜ BURAYA EKLENDİ ***
                        if self.check_affiliations_for_excluded_countries(affiliations_list):
                            turkey_excluded_count += 1
                            print(f"   [ATLA] PMID {pmid} - Türkiye affiliasyonu tespit edildi")
                            continue

                        if not author_names:
                            author_names = ["Yazar bilgisi yok"]

                        if affiliations_list:
                            formatted_affiliations = "\n".join([f"{i+1}. {aff}" for i, aff in enumerate(affiliations_list)])
                        else:
                            formatted_affiliations = ""

                        # DOI
                        doi_text = ""
                        article_ids_list = article.get('PubmedData', {}).get('ArticleIdList', [])
                        for id_obj in article_ids_list:
                            if hasattr(id_obj, 'attributes') and id_obj.attributes.get('IdType') == 'doi':
                                doi_text = str(id_obj)
                                break
                            elif str(id_obj).startswith("10.") and "/" in str(id_obj):
                                doi_text = str(id_obj)

                        # PMC URL
                        pmc_url = "Yok"
                        for id_item in article.get('PubmedData', {}).get('ArticleIdList', []):
                            if hasattr(id_item, 'attributes') and id_item.attributes.get('IdType') == 'pmc':
                                pmc_url = f"https://www.ncbi.nlm.nih.gov/pmc/articles/{id_item}/"
                                break
                        
                        # PDF İndirme
                        fulltext_downloaded = self.process_article(pmc_url, temp_folder, index, substance)
                        if fulltext_downloaded:
                            pdf_count += 1
                        elif abstract_full:
                            self.save_abstract_pdf(
                                title=article_title, 
                                abstract=abstract_full, 
                                authors=author_names,
                                affiliations=formatted_affiliations,
                                pmid=pmid, 
                                doi=doi_text, 
                                folder=temp_folder, 
                                index=index
                            )
                            pdf_count += 1
                        
                        if fulltext_downloaded or abstract_full:
                            if not download_folder_created:
                                os.makedirs(temp_folder, exist_ok=True)
                                download_folder_created = True

                        seen_pmids.add(pmid)
                        filtered_results.append(pmid)

                    retstart += batch_size
                    time.sleep(1)

                # Zipleme
                if os.path.exists(temp_folder):
                    pdf_files = [f for f in os.listdir(temp_folder) if f.lower().endswith(".pdf")]
                    if pdf_files:
                        self.zip_folder(temp_folder)
                    else:
                        os.rmdir(temp_folder)

                durum = f"{pdf_count} PDF indirildi" if pdf_count else "Makale bulunamadı"
                self.log_data.append([substance, pdf_count, turkey_excluded_count, durum])
                
                print(f"\n[ÖZET] {substance}: {pdf_count} PDF indirildi, {turkey_excluded_count} Türkiye makalesi hariç tutuldu")

            except Exception as e:
                print(f"[HATA] {substance}: {e}")
                self.log_data.append([substance, 0, 0, f"Hata: {str(e)}"])

        self.save_log_excel()

# --- GLOBAL DEĞİŞKEN VE SIGNAL HANDLER ---
downloader = None

def signal_handler(sig, frame):
    print("\nÇıkış sinyali alındı. Temizlik başlatılıyor...")
    if downloader:
       downloader.shutdown()
    if os.name == 'nt': 
        os.system("taskkill /f /im geckodriver.exe /T 2>nul")
        os.system("taskkill /f /im chromedriver.exe /T 2>nul")
    sys.exit(0) 

if __name__ == "__main__":
    import argparse
    
    signal.signal(signal.SIGINT, signal_handler)

    parser = argparse.ArgumentParser(description="PubMed etken madde bazlı makale indirici")
    parser.add_argument("--excel", default="PubMed-Etkin_Madde_Listesi.xlsx", help="Etken maddelerin Excel dosyası")
    parser.add_argument("--exclude_excel", default="exclude.xlsx", help="Hariç tutulacak kelimelerin Excel dosyası")
    parser.add_argument("--email", default="workpharmasoft@gmail.com", help="NCBI için email adresi")
    parser.add_argument("--start_date", default="2025-08-24", help="Arama başlangıç tarihi (YYYY-MM-DD)")
    parser.add_argument("--end_date", default="2025-11-20", help="Arama bitiş tarihi (YYYY-MM-DD)")
    parser.add_argument("--max_results", type=int, default=201, help="Her etken madde için maksimum makale sayısı")
    parser.add_argument("--species", default="humans", help="Species filter")
    parser.add_argument("--exclude_countries", default="", help="Hariç tutulacak ülkeler (virgülle ayrılmış)")
    
    args = parser.parse_args()
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
    args.excel = os.path.join(SCRIPT_DIR, args.excel)
    args.exclude_excel = os.path.join(SCRIPT_DIR, args.exclude_excel)
    
    start_dt = datetime.strptime(args.start_date, "%Y-%m-%d")
    end_dt = datetime.strptime(args.end_date, "%Y-%m-%d")

    downloader = PubMedDownloader(
        email=args.email,
        max_results=args.max_results,
        species_filter=args.species
    )
    
    downloader.run(
        excel_path=args.excel,
        exclude_excel_path=args.exclude_excel,
        article_types="",
        country_filter="Turkey,Türkiye,Turkiye,Turkish,TR,Adana, Adıyaman, Afyonkarahisar, Ağrı, Amasya, Ankara, Antalya, Artvin, Aydın, Balıkesir, Bilecik," \
                       "Bingöl, Bitlis, Bolu, Burdur, Bursa, Çanakkale, Çankırı, Çorum, Denizli, Diyarbakır, Edirne, Elazığ, Erzincan, Erzurum, Eskişehir, Gaziantep," \
                       "Giresun, Gümüşhane, Hakkâri, Hatay, Isparta, Mersin, İstanbul, İzmir, Kars, Kastamonu, Kayseri, Kırklareli, Kırşehir, Kocaeli, Konya, Kütahya, " \
                       "Malatya, Manisa, Kahramanmaraş, Mardin, Muğla, Muş, Nevşehir, Niğde, Ordu, Rize, Sakarya, Samsun, Siirt, Sinop, Sivas, Tekirdağ, Tokat, Trabzon, Tunceli," \
                       "Şanlıurfa, Uşak, Van, Yozgat, Zonguldak, Aksaray, Bayburt, Karaman, Kırıkkale, Batman, Şırnak, Bartın, Ardahan, Iğdır, Yalova, Karabük, Kilis, Osmaniye, Düzce",  # Tüm ülkeler dahil
        exclude_countries="",  # Türkiye Python'da filtreleniyor
        start_date=start_dt,
        end_date=end_dt
    )