/**
 * Główna funkcja przetwarzająca dane z arkusza Excel o nazwie "ACTUAL RULE"
 * oraz zapisująca je w arkuszach "Servers", "Services" i "Connections".
 *
 * @param workbook - Obiekt skoroszytu ExcelScript.Workbook.
 */
function main(workbook: ExcelScript.Workbook) {
    // Pobranie aktualnego arkusza "ACTUAL RULE".
    const sheetActualRule = workbook.getWorksheet("ACTUAL RULE");

    // Sprawdzenie istnienia arkusza "Servers" lub jego utworzenie.
    const sheetServers = workbook.getWorksheet("Servers") || workbook.addWorksheet("Servers");

    // Sprawdzenie istnienia arkusza "Services" lub jego utworzenie.
    const sheetServices = workbook.getWorksheet("Services") || workbook.addWorksheet("Services");

    // Sprawdzenie istnienia arkusza "Connections" lub jego utworzenie.
    const sheetConnections = workbook.getWorksheet("Connections") || workbook.addWorksheet("Connections");

    // Pobranie danych z arkusza "ACTUAL RULE".
    const actualRuleData = sheetActualRule.getUsedRange().getValues();

    // Przetworzenie danych z arkusza do unikalnych serwerów, usług i połączeń.
    const {uniqueServers, uniqueServices, connectionsData} = processActualRuleData(actualRuleData);

    // Wypełnienie arkusza "Servers" danymi o serwerach.
    populateSheetWithData(sheetServers, ["ID", "name", "details", "line"], formatServersData(uniqueServers));

    // Ustawienie kolejnych wierszy i ID dla usług.
    const startRowForServices = 237;
    const initialServiceID = 16392;
    const servicesData = Array.from(uniqueServices).map((service, index) => [initialServiceID + index, service]);

    // Wypełnienie arkusza "Services" danymi o usługach.
    populateSheetWithData(sheetServices, ["ID", "name"], servicesData, startRowForServices);

    // Wypełnienie arkusza "Connections" danymi o połączeniach.
    populateSheetWithData(sheetConnections, ["ID", "source IDs", "destination IDs", "service IDs", "line"], connectionsData);
}

/**
 * Funkcja analizuje dane z arkusza "ACTUAL RULE" i tworzy zestawy unikalnych serwerów i usług.
 *
 * @param actualRuleData - Tablica danych z arkusza "ACTUAL RULE".
 * @returns Obiekt zawierający:
 *          - uniqueServers: Mapa adresów IP do linii, w których występują.
 *          - uniqueServices: Zbiór unikalnych usług.
 *          - connectionsData: Tablica danych o połączeniach (pusta w tej wersji kodu).
 */
function processActualRuleData(actualRuleData: (string | number)[][]) {
    const uniqueServers = new Map<string, Set<string>>();
    const uniqueServices = new Set<string>();
    const connectionsData: (string | number)[][] = [];

    // Pętla po wszystkich wierszach danych (z pominięciem nagłówka).
    for (let i = 1; i < actualRuleData.length; i++) {
        const [sourceIPCell, destinationIPCell, serviceCell, line] = actualRuleData[i];

        // Rozdzielenie źródeł, celów i usług w razie wielu wartości w jednej komórce.
        const sourceIPs = (sourceIPCell as string).split("\n");
        const destinationIPs = (destinationIPCell as string).split("\n");
        const services = (serviceCell as string).split("\n");

        // Dodanie adresów IP do unikalnych serwerów.
        sourceIPs.forEach(ip => addLineToServerMap(uniqueServers, ip, line as string));
        destinationIPs.forEach(ip => addLineToServerMap(uniqueServers, ip, line as string));

        // Dodanie usług do zbioru unikalnych usług.
        services.forEach(service => uniqueServices.add(service));
    }

    return {uniqueServers, uniqueServices, connectionsData};
}

/**
 * Dodaje linię powiązaną z adresem IP do mapy serwerów.
 *
 * @param serverMap - Mapa adresów IP i linii, w których występują.
 * @param ip - Adres IP serwera.
 * @param line - Numer linii, w której adres występuje.
 */
function addLineToServerMap(serverMap: Map<string, Set<string>>, ip: string, line: string) {
    if (!serverMap.has(ip)) {
        serverMap.set(ip, new Set());
    }
    serverMap.get(ip)?.add(line);
}

/**
 * Formatuje dane serwerów do tabelarycznej struktury gotowej do zapisania w arkuszu Excel.
 *
 * @param uniqueServers - Mapa unikalnych serwerów i numerów linii, w których występują.
 * @returns Tablica wierszy do zapisania (z kolumnami: ID, adres IP, szczegóły, linia).
 */
function formatServersData(uniqueServers: Map<string, Set<string>>): (string | number)[][] {
    const serversData: (string | number)[][] = [];
    uniqueServers.forEach((lines, ip) => {
        const details = formatIPDetails(ip);
        lines.forEach(line => {
            serversData.push([serversData.length + 1, ip, details, line]);
        });
    });
    return serversData;
}

/**
 * Wypełnia arkusz Excel danymi, ustawiając nagłówki i wartości w odpowiednich komórkach.
 *
 * @param sheet - Arkusz Excel, w którym zostaną zapisane dane.
 * @param headers - Nagłówki kolumn tabeli.
 * @param data - Tablica wierszy danych do zapisania.
 * @param startRow - Opcjonalny numer wiersza początkowego (domyślnie 1).
 */
function populateSheetWithData(
    sheet: ExcelScript.Worksheet,
    headers: string[],
    data: (string | number)[][],
    startRow: number = 1
): void {
    if (startRow === 1) {
        sheet.getRange("A1:" + String.fromCharCode(64 + headers.length) + "1").setValues([headers]);
    }
    sheet.getRange(`A${startRow}:` +
        `${String.fromCharCode(64 + headers.length)}${startRow + data.length - 1}`)
        .setValues(data);
}

/**
 * Formatuje szczegóły dla podanego adresu IP.
 *
 * @param ip - Adres IP.
 * @returns Sformatowany adres IP lub szczegóły (np. przekształcenie `net_` na `net/`).
 */
function formatIPDetails(ip: string): string {
    if (ip.startsWith("net_")) {
        return ip.slice(4).replace(/_/g, "/");
    } else if (isIPAddress(ip)) {
        return ip;
    }
    return ip;
}

/**
 * Sprawdza, czy podana wartość jest poprawnym adresem IP.
 *
 * @param ip - Ciąg znaków do sprawdzenia.
 * @returns `true` jeśli jest to poprawny adres IP, w przeciwnym razie `false`.
 */
function isIPAddress(ip: string): boolean {
    const ipPattern = /^(\d{1,3}\.){3}\d{1,3}$/;
    return ipPattern.test(ip);
}

/**
 * Znajduje ID odpowiadające konkretnemu adresowi IP na podstawie danych serwerów.
 *
 * @param ip - Adres IP do wyszukania.
 * @param serversData - Tablica danych serwerów.
 * @returns ID serwera lub 0, jeśli nie znaleziono.
 */
function findIPID(ip: string, serversData: (string | number)[][]): number {
    const row = serversData.find(server => server[1] === ip);
    return row ? (row[0] as number) : 0;
}

/**
 * Znajduje ID odpowiadające konkretnej usłudze na podstawie danych usług.
 *
 * @param service - Nazwa usługi do wyszukania.
 * @param servicesData - Tablica danych usług.
 * @returns ID usługi lub 0, jeśli nie znaleziono.
 */
function findServiceID(service: string, servicesData: (string | number)[][]): number {
    const row = servicesData.find(srv => srv[1] === service);
    return row ? (row[0] as number) : 0;
}