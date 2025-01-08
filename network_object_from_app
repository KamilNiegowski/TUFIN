import json
import requests
import openpyxl
from requests.auth import HTTPBasicAuth

# Stałe definiujące ścieżki i konfigurację
CONFIG_FILE = "config.json"  # Plik konfiguracyjny z danymi API
EXCEL_FILE_PATH = "import_applications_template.xlsx"  # Plik Excel do aktualizacji

def load_config(file_path):
    """Wczytaj konfigurację z pliku JSON."""
    try:
        with open(file_path, 'r') as config_file:
            return json.load(config_file)
    except FileNotFoundError:
        print(f"Plik konfiguracyjny '{file_path}' nie został znaleziony.")
        exit(1)
    except json.JSONDecodeError:
        print(f"Nieprawidłowy format JSON w pliku: '{file_path}'.")
        exit(1)

def fetch_data_from_api(url, headers, auth):
    """Pobierz dane z API w formacie JSON."""
    try:
        response = requests.get(url, headers=headers, auth=auth, verify=False)
        response.raise_for_status()
        return response.json()
    except requests.exceptions.RequestException as e:
        print(f"Błąd podczas pobierania danych z API: {e}")
        exit(1)
    except ValueError:
        print("Nie udało się zdekodować JSON.")
        exit(1)

def update_excel(file_path, network_objects):
    """
    Zaktualizuj plik Excel na podstawie obiektów sieciowych.

    Argumenty:
        file_path (str): Ścieżka do pliku Excel.
        network_objects (list): Lista obiektów sieciowych z API.
    """
    try:
        workbook = openpyxl.load_workbook(file_path)
    except FileNotFoundError:
        print(f"Plik Excel '{file_path}' nie został znaleziony.")
        exit(1)

    # Sprawdź, czy arkusz 'servers' istnieje
    if "servers" not in workbook.sheetnames:
        print("Arkusz 'servers' nie istnieje. Tworzenie nowego arkusza.")
        sheet = workbook.create_sheet(title="servers")
        # Dodaj nagłówki
        sheet.append(["id", "name", "details", "comment", "member id", "application name"])
    else:
        sheet = workbook["servers"]

    # Dodaj nowe dane do arkusza 'servers'
    for obj in network_objects:
        sheet.append([
            obj.get("id", ""),
            obj.get("name", ""),
            obj.get("ip", ""),  # IP do kolumny 'details'
            obj.get("comment", ""),
            obj.get("application_id", ""),  # Application ID do kolumny 'member id'
            obj.get("application_name", "")  # Opcjonalne pole, jeśli istnieje w API
        ])

    # Zapisz zmiany w pliku Excel
    workbook.save(file_path)
    print(f"Plik Excel '{file_path}' został zaktualizowany w arkuszu 'servers'.")

def main():
    """
    Główna logika programu:
    - Pobranie konfiguracji.
    - Połączenie z API dla obu aplikacji i pobranie obiektów sieciowych.
    - Aktualizacja Excela.
    """
    # Wczytanie konfiguracji
    config = load_config(CONFIG_FILE)

    try:
        # Pobranie danych logowania i konfiguracji API
        username = config['tufin']['username']
        password = config['tufin']['password']
        app1_url = config['tufin']['secureapp_CMDB']
        app2_url = config['tufin']['secureapp_NAT']
    except KeyError as e:
        print(f"Brakuje potrzebnego klucza w konfiguracji: {e}")
        exit(1)

    # Uwierzytelnianie HTTP Basic
    auth = HTTPBasicAuth(username, password)
    headers = {'Accept': 'application/json'}

    # Pobieranie danych z API dla aplikacji 1
    print("Pobieranie obiektów sieciowych z aplikacji CMDB...")
    data_app1 = fetch_data_from_api(app1_url, headers, auth)
    network_objects_app1 = data_app1.get("network_objects", [])

    # Pobieranie danych z API dla aplikacji 2
    print("Pobieranie obiektów sieciowych z aplikacji NAT...")
    data_app2 = fetch_data_from_api(app2_url, headers, auth)
    network_objects_app2 = data_app2.get("network_objects", [])

    # Łączenie wyników z obu aplikacji
    all_network_objects = network_objects_app1 + network_objects_app2

    # Aktualizacja pliku Excel
    print("Aktualizacja pliku Excel...")
    update_excel(EXCEL_FILE_PATH, all_network_objects)

if __name__ == "__main__":
    main()
