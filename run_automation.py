import os
import re
import sys
import time
import random
import openpyxl
from playwright.sync_api import sync_playwright

# ANSI colors for console styling
BLUE = "\033[94m"
GREEN = "\033[92m"
YELLOW = "\033[93m"
RED = "\033[91m"
RESET = "\033[0m"
BOLD = "\033[1m"

def clean_company_name(name):
    if not name:
        return ""
    name_str = str(name).strip()
    # Remove suffixes like SAS, S.A.S., SA, S.A., LTDA, LIMITADA, etc. at the end
    cleaned = re.sub(r'\b(S\.?A\.?S\.?|S\.?A\.?|LTDA\.?|LIMITADA|S\sA\sS)\b', '', name_str, flags=re.IGNORECASE)
    cleaned = re.sub(r'\s+', ' ', cleaned).strip()
    return cleaned

def extract_colombian_phones(text):
    if not text:
        return [], []
    
    # Clean text to keep numbers, spaces, hyphens, and parentheses
    clean_text = re.sub(r'[^0-9\s\-\(\)\+]', ' ', text)
    
    # Colombian cell phone: starts with 3, 10 digits
    cell_matches = re.findall(r'\b(3\d{2}[-\s]?\d{3}[-\s]?\d{4})\b', clean_text)
    cells = []
    for c in cell_matches:
        num = re.sub(r'\D', '', c)
        if len(num) == 10 and num.startswith('3'):
            cells.append(num)
            
    # Colombian landlines starting with 601 (10 digits)
    landline_matches_10 = re.findall(r'\b(601[- \s]?\d{3}[- \s]?\d{4})\b', clean_text)
    landlines = []
    for l in landline_matches_10:
        num = re.sub(r'\D', '', l)
        if len(num) == 10 and num.startswith('601'):
            landlines.append(num)
            
    # Old 7 digit landlines (starts with 2-8, followed by 6 digits)
    landline_matches_7 = re.findall(r'\b([2-8]\d{6})\b', clean_text)
    for l in landline_matches_7:
        num = re.sub(r'\D', '', l)
        if len(num) == 7:
            full_num = "601" + num  # prefix with Bogota area code
            if full_num not in landlines:
                landlines.append(full_num)
                
    return list(set(cells)), list(set(landlines))

def detect_and_handle_captcha(page, engine):
    """
    Checks if a CAPTCHA challenge is active. If so, plays a beep, prints a message
    and pauses execution until the user manually solves it and the results page loads.
    """
    while True:
        url = page.url.lower()
        title = page.title().lower()
        
        is_captcha = False
        if engine == "Google":
            if "google.com/sorry" in url or "captcha" in title or "unusual traffic" in title:
                is_captcha = True
        else: # DuckDuckGo
            try:
                body_text = page.inner_text("body").lower()
                if "confirm this search was made by a human" in body_text or "anomaly" in url or "anomaly" in body_text:
                    is_captcha = True
            except:
                pass
                
        if is_captcha:
            # Sound a system beep (if supported by terminal/os)
            print("\a", end="")
            print(f"\n{RED}{BOLD}" + "!"*70)
            print(" [ALERTA] ¡Se ha detectado un CAPTCHA en el navegador!")
            print(" Por favor, resuelve el CAPTCHA manualmente en la ventana del navegador.")
            print(" El script se reanudará automáticamente una vez que carguen los resultados.")
            print("!"*70 + f"{RESET}\n")
            time.sleep(4)
        else:
            # Check if results are loaded
            try:
                if engine == "Google":
                    # Check if results container or no-results message exists
                    if page.query_selector("div#search, div.g, #topstuff"):
                        break
                else: # DuckDuckGo
                    if page.query_selector(".results, #links_wrapper, .result-link, .react-results--main"):
                        break
                time.sleep(1.5)
            except:
                time.sleep(1.5)

def scrape_google_results(page):
    results = []
    cards = page.query_selector_all('div.g, div.MjjYud')
    for card in cards:
        try:
            h3 = card.query_selector('h3')
            title = h3.inner_text() if h3 else ""
            
            link_el = card.query_selector('a')
            url = link_el.get_attribute('href') if link_el else ""
            
            # Google snippets are usually in div.VwiC3b or span
            snippet_el = card.query_selector('div.VwiC3b, div.kb0PBd')
            snippet = snippet_el.inner_text() if snippet_el else ""
            
            if title and url:
                results.append({
                    'title': title,
                    'url': url,
                    'snippet': snippet
                })
        except:
            continue
    return results

def scrape_ddg_results(page):
    results = []
    cards = page.query_selector_all('article, div.result, .links_main')
    for card in cards:
        try:
            title_el = card.query_selector('h2 a, [data-testid="result-title-a"], .result__title a')
            title = title_el.inner_text() if title_el else ""
            url = title_el.get_attribute('href') if title_el else ""
            
            snippet_el = card.query_selector('.result__snippet, [data-testid="result-snippet"], .result__body')
            snippet = snippet_el.inner_text() if snippet_el else ""
            
            if title and url:
                results.append({
                    'title': title,
                    'url': url,
                    'snippet': snippet
                })
        except:
            continue
    return results

def save_workbook_safe(wb, path):
    temp_path = path + ".tmp"
    while True:
        try:
            wb.save(temp_path)
            if os.path.exists(temp_path):
                os.replace(temp_path, path)
            break
        except PermissionError:
            print("\a", end="")
            print(f"\n{RED}{BOLD}" + "!"*75)
            print(" [ERROR] El archivo Excel está abierto por otro programa (como Excel).")
            print(f" Ruta: {path}")
            print(" Por favor, cierra el archivo y presiona ENTER en esta consola para continuar...")
            print("!"*75 + f"{RESET}\n")
            input()
        except Exception as e:
            print(f"{RED}[ERROR Guardado] No se pudo guardar el archivo: {e}{RESET}")
            break

def main():
    print(f"\n{BLUE}{BOLD}======================================================================")
    print("                AUTOMATIZADOR DE PROSPECTOS - COLOMBIA")
    print(f"======================================================================{RESET}\n")
    
    excel_path = os.path.abspath("prospecto_empresas_Bogota.xlsx")
    if not os.path.exists(excel_path):
        print(f"{RED}[ERROR] No se encontró el archivo '{excel_path}' en este directorio.{RESET}")
        sys.exit(1)
        
    print(f"{BLUE}[1/4] Cargando base de datos Excel...{RESET}")
    wb = openpyxl.load_workbook(excel_path)
    if "Prospectos" not in wb.sheetnames:
        print(f"{RED}[ERROR] No se encontró la hoja 'Prospectos' en el Excel.{RESET}")
        sys.exit(1)
        
    sheet = wb["Prospectos"]
    
    # Map headers to column indices
    col_map = {str(cell.value).strip(): idx + 1 for idx, cell in enumerate(sheet[1]) if cell.value is not None}
    
    required_cols = ["Razon_social"]
    missing_cols = [c for c in required_cols if c not in col_map]
    if missing_cols:
        print(f"{RED}[ERROR] Faltan columnas obligatorias en la fila 1: {missing_cols}{RESET}")
        sys.exit(1)
        
    # Check optional columns, output warnings if missing
    important_cols = [
        "Representante legal", 
        "Telefono conmutador -adnistrativo", 
        "Celular Empresa", 
        "LinkedIn_Contacto_1_Nombre",
        "LinkedIn_Contacto_1_Cargo",
        "LinkedIn_Contacto_1_Perfil_URL",
        "LinkedIn_Contacto_2_Nombre",
        "LinkedIn_Contacto_2_Cargo",
        "LinkedIn_Contacto_2_Perfil_URL",
        "Nombre de contacto",
        "Cargo",
        "Estado_Prospecto"
    ]
    
    # Normalize col_map keys (strip and ignore case for checks, but save original mapped index)
    # We will use normalized check
    norm_col_map = {k.lower(): v for k, v in col_map.items()}
    
    # We verify or inject missing columns in memory (openpyxl can handle adding columns)
    # Let's check which important columns are missing
    max_col = sheet.max_column
    for col_name in important_cols:
        norm_name = col_name.lower()
        if norm_name not in norm_col_map:
            max_col += 1
            sheet.cell(row=1, column=max_col, value=col_name)
            col_map[col_name] = max_col
            norm_col_map[norm_name] = max_col
            print(f"{YELLOW}[Aviso] Columna agregada automáticamente: '{col_name}'{RESET}")
            
    # Calculate stats
    total_rows = sheet.max_row - 1
    processed_count = 0
    pending_rows = []
    
    status_col_idx = col_map["Estado_Prospecto"]
    company_col_idx = col_map["Razon_social"]
    
    for r in range(2, sheet.max_row + 1):
        company = sheet.cell(row=r, column=company_col_idx).value
        if not company:
            continue
        status_val = sheet.cell(row=r, column=status_col_idx).value
        if status_val in ["Procesado", "No encontrado"]:
            processed_count += 1
        else:
            pending_rows.append(r)
            
    print(f"\n{GREEN}Estadísticas de la Base de Datos:")
    print(f"  - Total empresas registradas: {total_rows}")
    print(f"  - Empresas ya procesadas:     {processed_count}")
    print(f"  - Empresas pendientes:        {len(pending_rows)}{RESET}\n")
    
    if len(pending_rows) == 0:
        print(f"{GREEN}¡Todas las empresas han sido procesadas!{RESET}")
        sys.exit(0)
        
    # Interactive Configuration
    try:
        ans_limit = input(f"{BOLD}¿Cuántas empresas pendientes deseas procesar en esta ejecución?{RESET} (Ej: 10, 50, o escribe 'todas'): ").strip().lower()
        if ans_limit == "todas" or ans_limit == "":
            limit = len(pending_rows)
        else:
            limit = int(ans_limit)
            limit = min(limit, len(pending_rows))
    except ValueError:
        limit = 10
        
    print(f"\nSelecciona el motor de búsqueda:")
    print("  1. Google (Recomendado - Búsqueda más precisa y perfiles actualizados)")
    print("  2. DuckDuckGo (Alternativa)")
    ans_engine = input(f"{BOLD}Elige una opción (1 o 2, por defecto 1):{RESET} ").strip()
    engine = "DuckDuckGo" if ans_engine == "2" else "Google"
    
    print(f"\n{BLUE}[2/4] Iniciando navegador en modo visible...{RESET}")
    
    with sync_playwright() as p:
        # Launch headed chromium browser
        browser = p.chromium.launch(headless=False, args=["--start-maximized"])
        # Create context with standard window size to look human
        context = browser.new_context(
            viewport={"width": 1280, "height": 800},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
        )
        page = context.new_page()
        
        print(f"{GREEN}Navegador listo. Procesando {limit} empresas usando {engine}...{RESET}\n")
        
        count = 0
        for row_idx in pending_rows[:limit]:
            count += 1
            company_raw = sheet.cell(row=row_idx, column=company_col_idx).value
            company_clean = clean_company_name(company_raw)
            
            rep_col_idx = col_map.get("Representante legal") or col_map.get("Representante legal ")
            rep_name = sheet.cell(row=row_idx, column=rep_col_idx).value if rep_col_idx else None
            
            print(f"{BOLD}[Fila {row_idx}] ({count}/{limit}) Empresa: {company_raw}{RESET}")
            print(f"  -> Nombre simplificado: '{company_clean}'")
            
            # --- 1. BÚSQUEDA DE TELÉFONO ---
            print(f"  - Buscando teléfono en {engine}...")
            phone_query = f'"{company_clean}" telefono bogota conmutador'
            
            # Perform search
            try:
                if engine == "Google":
                    page.goto("https://www.google.com")
                    # Handle Google consent dialog if present
                    try:
                        accept_btn = page.query_selector('button:has-text("Aceptar todo"), button:has-text("Acepto"), button:has-text("Accept all")')
                        if accept_btn:
                            accept_btn.click()
                    except:
                        pass
                else:
                    page.goto("https://duckduckgo.com")
                
                # Fill search input
                page.wait_for_selector('[name="q"]', timeout=8000)
                search_input = page.locator('[name="q"]')
                search_input.fill(phone_query)
                search_input.press("Enter")
                
                # Wait & check CAPTCHA
                detect_and_handle_captcha(page, engine)
                
                # Scrape results
                if engine == "Google":
                    search_results = scrape_google_results(page)
                else:
                    search_results = scrape_ddg_results(page)
                    
            except Exception as e:
                print(f"  {RED}[ERROR Búsqueda Teléfono] {e}{RESET}")
                search_results = []
                
            # Parse phone numbers from search results
            found_cells = []
            found_landlines = []
            
            for res in search_results[:5]: # Analyze top 5 snippets
                cells, landlines = extract_colombian_phones(res['snippet'])
                found_cells.extend(cells)
                found_landlines.extend(landlines)
                
                # also check titles
                cells_t, landlines_t = extract_colombian_phones(res['title'])
                found_cells.extend(cells_t)
                found_landlines.extend(landlines_t)
                
            found_cells = list(set(found_cells))
            found_landlines = list(set(found_landlines))
            
            landline_str = ", ".join(found_landlines) if found_landlines else ""
            cell_str = ", ".join(found_cells) if found_cells else ""
            
            if landline_str:
                print(f"    {GREEN}Conmutador(es) encontrado(s): {landline_str}{RESET}")
            if cell_str:
                print(f"    {GREEN}Celular(es) encontrado(s): {cell_str}{RESET}")
                
            # --- 2. BÚSQUEDA DE LINKEDIN ---
            print(f"  - Buscando directivos en LinkedIn...")
            # Query targeted at high-level positions in that company
            linkedin_query = f'"{company_clean}" ("CEO" OR "Gerente" OR "Director" OR "Fundador" OR "Ventas" OR "Comercial" OR "Sistemas" OR "Tecnologia") site:linkedin.com/in/'
            
            linkedin_results = []
            try:
                page.goto("https://www.google.com" if engine == "Google" else "https://duckduckgo.com")
                page.wait_for_selector('[name="q"]', timeout=8000)
                search_input = page.locator('[name="q"]')
                search_input.fill(linkedin_query)
                search_input.press("Enter")
                
                # Check CAPTCHA
                detect_and_handle_captcha(page, engine)
                
                if engine == "Google":
                    linkedin_results = scrape_google_results(page)
                else:
                    linkedin_results = scrape_ddg_results(page)
            except Exception as e:
                print(f"  {RED}[ERROR Búsqueda LinkedIn] {e}{RESET}")
                linkedin_results = []
                
            # Filter and parse LinkedIn profiles
            contacts = []
            for res in linkedin_results:
                url = res['url']
                if 'linkedin.com/in/' in url:
                    title = res['title']
                    # Clean title: typical title: "Nombre Apellido - Cargo - Empresa | LinkedIn"
                    # We split by - and | to extract name
                    parts = title.split('|')[0].split('-')
                    name = parts[0].strip()
                    
                    # Try to infer position from title and snippet
                    cargo = "Directivo / Contacto"
                    combined_text = (title + " " + res['snippet']).lower()
                    if 'gerente' in combined_text:
                        cargo = "Gerente"
                    elif 'ceo' in combined_text:
                        cargo = "CEO"
                    elif 'director' in combined_text:
                        cargo = "Director"
                    elif 'fundador' in combined_text or 'founder' in combined_text:
                        cargo = "Fundador"
                    elif 'ventas' in combined_text or 'comercial' in combined_text:
                        cargo = "Gerente Comercial / Ventas"
                    elif 'sistemas' in combined_text or 'tecnologia' in combined_text or 'ti' in combined_text:
                        cargo = "Director / Jefe de TI/Sistemas"
                    elif len(parts) > 1:
                        # Fallback: take second part of title as cargo if it's not the company name
                        candidate = parts[1].strip()
                        if company_clean.lower() not in candidate.lower() and len(candidate) > 3:
                            cargo = candidate
                            
                    contacts.append({
                        'name': name,
                        'cargo': cargo,
                        'url': url
                    })
            
            # --- 3. BÚSQUEDA DEL REPRESENTANTE LEGAL (SI APLICA) ---
            # If we didn't find at least 2 profiles, search for the Legal Representative specifically
            if rep_name and len(contacts) < 2:
                print(f"  - Buscando representante legal en LinkedIn: '{rep_name}'...")
                rep_query = f'"{rep_name}" "{company_clean}" site:linkedin.com/in/'
                try:
                    page.goto("https://www.google.com" if engine == "Google" else "https://duckduckgo.com")
                    page.wait_for_selector('[name="q"]', timeout=8000)
                    search_input = page.locator('[name="q"]')
                    search_input.fill(rep_query)
                    search_input.press("Enter")
                    detect_and_handle_captcha(page, engine)
                    
                    if engine == "Google":
                        rep_results = scrape_google_results(page)
                    else:
                        rep_results = scrape_ddg_results(page)
                        
                    for res in rep_results:
                        url = res['url']
                        if 'linkedin.com/in/' in url:
                            if not any(c['url'] == url for c in contacts):
                                contacts.append({
                                    'name': rep_name,
                                    'cargo': "Representante Legal",
                                    'url': url
                                })
                                break
                except Exception as e:
                    print(f"    {RED}[ERROR Búsqueda Rep. Legal] {e}{RESET}")
            
            # Unique contacts
            unique_contacts = []
            seen_urls = set()
            for c in contacts:
                if c['url'] not in seen_urls:
                    seen_urls.add(c['url'])
                    unique_contacts.append(c)
            
            print(f"    {GREEN}Contactos encontrados en LinkedIn: {len(unique_contacts)}{RESET}")
            for i, c in enumerate(unique_contacts[:2]):
                print(f"      Contacto {i+1}: {c['name']} ({c['cargo']})")
                
            # Write to Excel cells
            sheet.cell(row=row_idx, column=col_map["Telefono conmutador -adnistrativo"], value=landline_str)
            sheet.cell(row=row_idx, column=col_map["Celular Empresa"], value=cell_str)
            
            # Contact 1 details
            if len(unique_contacts) >= 1:
                c1 = unique_contacts[0]
                sheet.cell(row=row_idx, column=col_map["LinkedIn_Contacto_1_Nombre"], value=c1['name'])
                sheet.cell(row=row_idx, column=col_map["LinkedIn_Contacto_1_Cargo"], value=c1['cargo'])
                sheet.cell(row=row_idx, column=col_map["LinkedIn_Contacto_1_Perfil_URL"], value=c1['url'])
                
                # Also save to main contact columns
                if "Nombre de contacto" in col_map:
                    sheet.cell(row=row_idx, column=col_map["Nombre de contacto"], value=c1['name'])
                if "Cargo" in col_map:
                    sheet.cell(row=row_idx, column=col_map["Cargo"], value=c1['cargo'])
                    
            # Contact 2 details
            if len(unique_contacts) >= 2:
                c2 = unique_contacts[1]
                sheet.cell(row=row_idx, column=col_map["LinkedIn_Contacto_2_Nombre"], value=c2['name'])
                sheet.cell(row=row_idx, column=col_map["LinkedIn_Contacto_2_Cargo"], value=c2['cargo'])
                sheet.cell(row=row_idx, column=col_map["LinkedIn_Contacto_2_Perfil_URL"], value=c2['url'])
                
            # Update status
            if landline_str or cell_str or unique_contacts:
                sheet.cell(row=row_idx, column=col_map["Estado_Prospecto"], value="Procesado")
                sheet.cell(row=row_idx, column=col_map["Notas"], value=f"Encontrado vía {engine} el {time.strftime('%Y-%m-%d')}")
            else:
                sheet.cell(row=row_idx, column=col_map["Estado_Prospecto"], value="No encontrado")
                sheet.cell(row=row_idx, column=col_map["Notas"], value=f"Sin resultados en {engine} el {time.strftime('%Y-%m-%d')}")
                
            # Save progress incrementally
            save_workbook_safe(wb, excel_path)
            
            # Moderate random sleep between companies to mimic human browsing behavior
            sleep_time = random.uniform(4.0, 7.5)
            print(f"  {YELLOW}Esperando {sleep_time:.2f} segundos para evitar bloqueos...{RESET}\n")
            time.sleep(sleep_time)
            
        # Close browser
        browser.close()
        
    print(f"\n{GREEN}{BOLD}======================================================================{RESET}")
    print(f"{GREEN}{BOLD}   ¡PROCESAMIENTO FINALIZADO! Se procesaron {count} empresas con éxito.{RESET}")
    print(f"{GREEN}{BOLD}======================================================================{RESET}\n")

if __name__ == '__main__':
    main()
