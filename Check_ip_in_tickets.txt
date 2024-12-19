import json
import requests
from requests.auth import HTTPBasicAuth
import warnings

# Wczytaj konfigurację
with open('config.json', 'r') as config_file:
    config = json.load(config_file)

warnings.filterwarnings("ignore")

# Dane konfiguracyjne
username = config['tufin']['username']
password = config['tufin']['password']
base_url = config['tufin']['change_test']
ip_to_check = input("Wprowadź adres IP do sprawdzenia: ")

# Nagłówki
headers = {'Accept': 'application/json'}

# Maksymalna liczba ticketów na jedno żądanie
max_tickets_per_request = 100


# Funkcja do wyciągania adresów IP ze źródeł lub celów
def extract_ip_addresses(access_request, key):
    """Wyciąga adresy IP z listy źródeł (sources) lub celów (destinations)."""
    key_suffix = "source" if key == "sources" else "destination"
    ip_addresses = []

    if isinstance(access_request, list):
        # Iteruj po elementach listy
        for req in access_request:
            if isinstance(req, dict):
                entries = req.get(key, {}).get(key_suffix, [])
                ip_addresses.extend([
                    entry.get("ip_address")
                    for entry in entries
                    if isinstance(entry, dict) and entry.get("type") == "IP" and "ip_address" in entry
                ])
    elif isinstance(access_request, dict):
        # Przetwarzaj access_request jako słownik
        entries = access_request.get(key, {}).get(key_suffix, [])
        ip_addresses = [
            entry.get("ip_address")
            for entry in entries
            if isinstance(entry, dict) and entry.get("type") == "IP" and "ip_address" in entry
        ]

    return ip_addresses


# Pobierz listę ticketów z paginacją
start = 0
all_tickets = []
tickets_with_ip = []  # Lista ticketów, w których znaleziono dany adres IP

while True:
    print(f"Pobieranie ticketów od start: {start}")
    response = requests.get(
        url=f'{base_url}/tickets?start={start}&limit={max_tickets_per_request}',
        auth=HTTPBasicAuth(username, password),
        headers=headers,
        verify=False
    )

    # Sprawdź odpowiedź
    if response.status_code != 200:
        print(f"Błąd pobierania ticketów: {response.status_code}")
        break

    # Parsowanie JSON
    tickets_response = response.json()
    tickets_list = tickets_response.get('tickets', {}).get('ticket', [])

    # Jeśli lista ticketów jest pusta, kończymy paginację
    if not tickets_list:
        print("Nie znaleziono więcej ticketów. Kończę paginację.")
        break

    # Dodaj pobrane tickety do listy
    all_tickets.extend(tickets_list)

    # Jeśli liczba zwróconych ticketów jest mniejsza niż limit, kończymy
    if len(tickets_list) < max_tickets_per_request:
        print("Osiągnięto koniec listy ticketów.")
        break

    # Zwiększ start
    start += max_tickets_per_request

print(f"Znaleziono {len(all_tickets)} ticketów.")

# Iteracja po każdym tickecie
for ticket in all_tickets:
    ticket_id = ticket['id']
    ticket_status = ticket.get('status', '')  # Pobierz status ticketu
    close_date = ticket.get('close_date', 'Brak daty zamknięcia')  # Pobranie daty zamknięcia

    # Sprawdź status ticketu
    if ticket_status != "Ticket Closed":
        continue

    try:
        # Pobranie szczegółów ticketu
        ticket_details = requests.get(
            url=f'{base_url}/tickets/{ticket_id}',
            auth=HTTPBasicAuth(username, password),
            headers=headers,
            verify=False
        ).json()
    except ValueError as e:
        print(f"Błąd parsowania JSON dla ticketu {ticket_id}: {e}")
        continue

    # Przetwarzanie pól w ticket_details
    first_step = ticket_details.get('steps', {}).get('step', [])[0]
    tasks = first_step.get('tasks', {}).get('task', {})
    fields = tasks.get('fields', {}).get('field', [])

    for field in fields:
        if field.get("@xsi.type") == "multi_access_request":
            access_request = field.get("access_request", {})

            # Pobierz źródła i cele
            sources = extract_ip_addresses(access_request, "sources")
            destinations = extract_ip_addresses(access_request, "destinations")

            # Sprawdź wszystkie adresy w źródłach i celach
            if ip_to_check in sources or ip_to_check in destinations:
                tickets_with_ip.append((ticket_id, close_date))

# Usunięcie duplikatów w liście ticketów
tickets_with_ip = list(set(tickets_with_ip))

# Wyświetlenie wyników
if tickets_with_ip:
    print(f"\nAdres IP {ip_to_check} znaleziono w następujących ticketach:")
    for ticket_id, close_date in tickets_with_ip:
        print(f" - Ticket ID: {ticket_id}, Data zamknięcia: {close_date}")
else:
    print(f"\nAdres IP {ip_to_check} nie został znaleziony w żadnym tickecie.")
