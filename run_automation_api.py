import os
import re
import sys
import time
import random
import openpyxl
import requests

# ANSI colors for console styling
BLUE = "\033[94m"
GREEN = "\033[92m"
YELLOW = "\033[93m"
RED = "\033[91m"
RESET = "\033[0m"
BOLD = "\033[1m"

API_KEY = "b640ceaa970be592a40f3611517f5928864ea30f"

def clean_company_name(name):
    if not name:
        return ""
    name_str = str(name).strip()
    # Remove suffixes like SAS, S.A.S., SA, S.A., LTDA, LIMITADA, etc. at the end
    cleaned = re.sub(r'\b(S\.?A\.?S\.?|S\.?A\.?|LTDA\.?|LIMITADA|S\sA\sS)\b', '', name_str, flags=re.IGNORECASE)
    # Remove dots and extra whitespace
    cleaned = cleaned.replace(".", "")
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

def query_serper(query, api_key):
    url = "https://google.serper.dev/search"
    headers = {
        "X-API-KEY": api_key,
        "Content-Type": "application/json"
    }
    payload = {
        "q": query,
        "gl": "co",  # Colombia
        "hl": "es"   # Spanish
    }
    try:
        response = requests.post(url, headers=headers, json=payload, timeout=15)
        if response.status_code == 200:
            data = response.json()
            results = []
            for item in data.get("organic", []):
                results.append({
                    "title": item.get("title", ""),
                    "url": item.get("link", ""),
                    "snippet": item.get("snippet", "")
                })
            return results
        elif response.status_code == 403 or "credit" in response.text.lower():
            print(f"\n{RED}{BOLD}[ERROR CRÍTICO] Se han agotado los créditos de la API o la clave es inválida (Status {response.status_code}).{RESET}")
            print(f"{RED}Deteniendo la ejecución de forma segura para no dañar los registros restantes.{RESET}\n")
            sys.exit(1)
        else:
            print(f"\n{RED}{BOLD}[ERROR API] Código de estado {response.status_code}: {response.text}{RESET}")
            print(f"{RED}Deteniendo la ejecución para la seguridad de tus datos.{RESET}\n")
            sys.exit(1)
    except requests.exceptions.RequestException as e:
        print(f"\n{RED}{BOLD}[ERROR RED] Error de conexión o red: {e}{RESET}")
        print(f"{RED}Deteniendo la ejecución para evitar falsos 'No encontrado'.{RESET}\n")
        sys.exit(1)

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
    print("           AUTOMATIZADOR DE PROSPECTOS - COLOMBIA (API EDITION)")
    print(f"======================================================================{RESET}\n")
    
    excel_path = r"C:\Users\Galiatech\Downloads\Automatizacion\prospecto_empresas_Bogota.xlsx"
    if not os.path.exists(excel_path):
        print(f"{RED}[ERROR] No se encontró el archivo '{excel_path}' en este directorio.{RESET}")
        sys.exit(1)
        
    print(f"{BLUE}[1/3] Cargando base de datos Excel...{RESET}")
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
    norm_col_map = {k.lower(): v for k, v in col_map.items()}
    
    # We verify or inject missing columns in memory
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
        
    print(f"\n{GREEN}[2/3] Iniciando búsquedas optimizadas mediante Serper.dev API...{RESET}\n")
    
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
        print(f"  - Buscando teléfono vía API...")
        phone_query = f'"{company_clean}" telefono bogota conmutador'
        search_results = query_serper(phone_query, API_KEY)
            
        # Parse phone numbers from search results
        found_cells = []
        found_landlines = []
        
        for res in search_results[:5]:  # Analyze top 5 snippets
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
        print(f"  - Buscando directivos en LinkedIn vía API...")
        linkedin_query = f'"{company_clean}" ("CEO" OR "Gerente" OR "Director" OR "Fundador" OR "Ventas" OR "Comercial" OR "Sistemas" OR "Tecnologia") site:linkedin.com/in/'
        linkedin_results = query_serper(linkedin_query, API_KEY)
            
        # Filter and parse LinkedIn profiles
        contacts = []
        for res in linkedin_results:
            url = res['url']
            if 'linkedin.com/in/' in url:
                title = res['title']
                # Clean title: typical title: "Nombre Apellido - Cargo - Empresa | LinkedIn"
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
        if rep_name and len(contacts) < 2:
            print(f"  - Buscando representante legal en LinkedIn: '{rep_name}'...")
            rep_query = f'"{rep_name}" "{company_clean}" site:linkedin.com/in/'
            rep_results = query_serper(rep_query, API_KEY)
                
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
            sheet.cell(row=row_idx, column=col_map["Notas"], value=f"Encontrado vía API el {time.strftime('%Y-%m-%d')}")
        else:
            sheet.cell(row=row_idx, column=col_map["Estado_Prospecto"], value="No encontrado")
            sheet.cell(row=row_idx, column=col_map["Notas"], value=f"Sin resultados en API el {time.strftime('%Y-%m-%d')}")
            
        # Save progress incrementally
        save_workbook_safe(wb, excel_path)
        
        # Polite delay to be nice to API rates and look natural (0.6 to 1.2s instead of 5-8s)
        sleep_time = random.uniform(0.6, 1.2)
        print(f"  {YELLOW}Espera de cortesía: {sleep_time:.2f}s...{RESET}\n")
        time.sleep(sleep_time)
        
    print(f"\n{GREEN}{BOLD}======================================================================{RESET}")
    print(f"{GREEN}{BOLD}   ¡PROCESAMIENTO FINALIZADO! Se procesaron {count} empresas con éxito.{RESET}")
    print(f"{GREEN}{BOLD}======================================================================{RESET}\n")

if __name__ == '__main__':
    main()
