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
    def __init__(self, email, days, max_results, species_filter=""):
        Entrez.email = email
        self.days = days
        self.max_results = max_results
        self.species_filter = species_filter.lower()
        self.exclude_words = []
        self.log_data = []
        self.driver = None  # global driver referansı, genellikle None kalacak

    def read_excel_column(self, excel_path):
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        return [str(cell.value).strip() for cell in ws['A'] if cell.value]

    def set_exclude_words(self, exclude_list):
        self.exclude_words = [w.lower() for w in exclude_list]

    def build_search_term(self, query, start_date, end_date, article_types="", country_filter=""):
        article_type_filters = ""
        if article_types.strip():
            types_list = article_types.split(",")
            type_queries = [f'"{atype.strip()}"[ptyp]' for atype in types_list]
            article_type_filters = " AND (" + " OR ".join(type_queries) + ")"

        country_query = ""
        if country_filter.strip():
            country_query = f' AND ("{country_filter}"[Affiliation])'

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

    def save_abstract_pdf(self, title, abstract, authors, folder, index):
        if not os.path.exists(folder):
            os.makedirs(folder, exist_ok=True)

        save_path = os.path.join(folder, f"abstract_{index}.pdf")
        if os.path.exists(save_path):
            return

        pdf = FPDF()
        pdf.add_page()

        pdf.add_font('DejaVu', '', 'dejavu-fonts-ttf-2.37/ttf/DejaVuSans.ttf', uni=True)
        pdf.set_font('DejaVu', '', 14)
        pdf.multi_cell(0, 10, f"Title: {title}")
        pdf.ln(5)

        pdf.set_font('DejaVu', '', 12)
        pdf.multi_cell(0, 10, f"Authors: {', '.join(authors)}")
        pdf.ln(5)

        pdf.set_font('DejaVu', '', 11)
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
        log_path = os.path.join(os.getcwd(), "pubmed_indirme_logu.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Etken Madde", "Toplam Makale", "Durum"])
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

    def run(self, excel_path, exclude_excel_path, article_types="", country_filter="", start_date=None, end_date=None):
        active_substances = self.read_excel_column(excel_path)
        exclude_words = self.read_excel_column(exclude_excel_path)
        self.set_exclude_words(exclude_words)

        if not end_date:
            end_date = datetime.today()
        if not start_date:
            start_date = end_date - timedelta(days=self.days)

        start_str = start_date.strftime("%Y/%m/%d")
        end_str = end_date.strftime("%Y/%m/%d")
        

        base_download_folder = os.path.join(os.getcwd(), "pubmed-dergiler")
        os.makedirs(base_download_folder, exist_ok=True)

        for substance in active_substances:
            print(f"[İşleniyor] {substance}")
            try:
                search_term = self.build_search_term(substance, start_str, end_str, article_types, country_filter)
                retstart = 0
                filtered_results = []
                seen_pmids = set()
                batch_size = 50
                pdf_count = 0  # <--- Gerçek PDF sayısı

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

                        if any(ex_kw in article_title.lower() or ex_kw in abstract_full.lower() for ex_kw in self.exclude_words):
                            continue

                        authors = article['MedlineCitation']['Article'].get('AuthorList', [])
                        author_names = [f"{a['ForeName']} {a['LastName']}" for a in authors if 'ForeName' in a and 'LastName' in a]
                        if not author_names:
                            author_names = ["Yazar bilgisi yok"]

                        pmc_url = "Yok"
                        for id_item in article.get('PubmedData', {}).get('ArticleIdList', []):
                            if id_item.attributes.get('IdType') == 'pmc':
                                pmc_url = f"https://www.ncbi.nlm.nih.gov/pmc/articles/{id_item}/"
                                break

                        fulltext_downloaded = self.process_article(pmc_url, temp_folder, index, substance)
                        if fulltext_downloaded:
                            pdf_count += 1
                        elif abstract_full:
                            self.save_abstract_pdf(article_title, abstract_full, author_names, temp_folder, index)
                            pdf_count += 1

                        if fulltext_downloaded or abstract_full:
                            if not download_folder_created:
                                os.makedirs(temp_folder, exist_ok=True)
                                download_folder_created = True

                        seen_pmids.add(pmid)
                        filtered_results.append(pmid)

                    retstart += batch_size
                    time.sleep(1)

                if os.path.exists(temp_folder):
                    pdf_files = [f for f in os.listdir(temp_folder) if f.lower().endswith(".pdf")]
                    if pdf_files:
                        self.zip_folder(temp_folder)
                    else:
                        os.rmdir(temp_folder)

                durum = f"{pdf_count} PDF indirildi" if pdf_count else "Makale bulunamadı"
                self.log_data.append([substance, pdf_count, durum])

            except Exception as e:
                print(f"[HATA] {substance}: {e}")
                self.log_data.append([substance, 0, f"Hata: {str(e)}"])

        self.save_log_excel()
downloader = None
def signal_handler(sig, frame):
    print("\nÇıkış sinyali alındı. Temizlik başlatılıyor...")
    if downloader:
       downloader.shutdown()
    os.system("taskkill /f /im geckodriver.exe /T")
    os.system("taskkill /f /im chromedriver.exe /T")
    os.system("taskkill /f /im IEDriverServer.exe /T")
    sys.exit(0) 


if __name__ == "__main__":
    import argparse

    signal.signal(signal.SIGINT, signal_handler)
    # signal.signal(signal.SIGTERM, signal_handler)

    parser = argparse.ArgumentParser(description="PubMed etken madde bazlı makale indirici")
    parser.add_argument("--excel", default="PubMed-etken_madde_listesi_2.xlsx", help="Etken maddelerin Excel dosyası (varsayılan: PubMed-etken_madde_listesi.xlsx)")
    parser.add_argument("--exclude_excel", default="exclude.xlsx", help="Hariç tutulacak kelimelerin Excel dosyası")
    parser.add_argument("--email", default="workpharmasoft@gmail.com", help="NCBI için email adresi")
    parser.add_argument("--days", type=int, default=12, help="Kaç gün geriye arama yapılacak")
    parser.add_argument("--max_results", type=int, default=200, help="Her etken madde için maksimum makale sayısı")
    parser.add_argument("--species", default="", help="Species filter (humans, other animals, veya boş)")
    args = parser.parse_args()

    downloader = PubMedDownloader(
        email=args.email,
        days=args.days,
        max_results=args.max_results,
        species_filter=args.species
    )
    downloader.run(args.excel, args.exclude_excel)
