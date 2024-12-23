/**
 * Główna funkcja przetwarzająca dane z arkusza Excel "ACTUAL RULE"
 * oraz zapisująca je w arkuszach "Servers", "Services" i "Connections".
 *
 * @param workbook - Obiekt skoroszytu ExcelScript.Workbook.
 */
function main(workbook: ExcelScript.Workbook) {
    const sheetActualRule = workbook.getWorksheet("ACTUAL RULE");
    const sheetServers = getOrAddWorksheet(workbook, "Servers");
    const sheetServices = getOrAddWorksheet(workbook, "Services");
    const sheetConnections = getOrAddWorksheet(workbook, "Connections");

    // Dodaj walidację struktury danych
    if (!sheetActualRule) {
        throw new Error('Arkusz "ACTUAL RULE" nie istnieje.');
    }

    const actualRuleData = sheetActualRule.getUsedRange()?.getValues();
    // Sprawdzenie, czy dane faktycznie istnieją
    if (!actualRuleData || actualRuleData.length < 2) {
        throw new Error('Brak danych w arkuszu "ACTUAL RULE".');
    }

    const {uniqueServers, uniqueServices, connectionsData} = processActualRuleData(actualRuleData);

    populateSheetWithData(sheetServers, ["ID", "Name", "Details", "Line"], formatServersData(uniqueServers));

    const START_ROW_FOR_SERVICES = 237;
    const INITIAL_SERVICE_ID = 16392;
    const servicesData = Array.from(uniqueServices).map((service, index) => [INITIAL_SERVICE_ID + index, service]);
    populateSheetWithData(sheetServices, ["ID", "Name"], servicesData, START_ROW_FOR_SERVICES);

    populateSheetWithData(sheetConnections, ["ID", "Source IDs", "Destination IDs", "Service IDs", "Line"], connectionsData);
}

/**
 * Pobiera istniejący arkusz Excel lub tworzy nowy, jeśli nie ma takiego.
 *
 * @param workbook - Obiekt skoroszytu ExcelScript.Workbook.
 * @param sheetName - Nazwa arkusza.
 * @returns Obiekt arkusza Excel.
 */
function getOrAddWorksheet(workbook: ExcelScript.Workbook, sheetName: string): ExcelScript.Worksheet {
    try {
        return workbook.getWorksheet(sheetName) || workbook.addWorksheet(sheetName);
    } catch (error) {
        throw new Error(`Nie udało się utworzyć lub pobrać arkusza: ${sheetName}. Szczegóły: ${error.message}`);
    }
}

/**
 * Przetwarza dane z arkusza "ACTUAL RULE".
 *
 * @param actualRuleData - Tablica danych z arkusza "ACTUAL RULE".
 * @returns Unikalne serwery, usługi oraz dane połączeń.
 */
function processActualRuleData(actualRuleData: (string | number)[][]) {
    const uniqueServers = new Map<string, Set<string>>();
    const uniqueServices = new Set<string>();
    const connectionsData: (string | number)[][] = [];

    for (let i = 1; i < actualRuleData.length; i++) {
        const [sourceIPCell, destinationIPCell, serviceCell, lineNumber] = actualRuleData[i];

        if (typeof sourceIPCell !== 'string' || typeof destinationIPCell !== 'string' || typeof serviceCell !== 'string') {
            continue; // Pomijamy nieprawidłowe wiersze
        }

        const sourceIPs = sourceIPCell.split("\n");
        const destinationIPs = destinationIPCell.split("\n");
        const services = serviceCell.split("\n");

        sourceIPs.forEach(ip => addLineToServerMap(uniqueServers, ip, lineNumber as string));
        destinationIPs.forEach(ip => addLineToServerMap(uniqueServers, ip, lineNumber as string));
        services.forEach(service => uniqueServices.add(service));

        // Dodanie danych do connectionsData
        for (const sourceIP of sourceIPs) {
            for (const destinationIP of destinationIPs) {
                for (const service of services) {
                    connectionsData.push([generateUniqueId(), sourceIP, destinationIP, service, lineNumber]);
                }
            }
        }
    }

    return {uniqueServers, uniqueServices, connectionsData};
}

/**
 * Wypełnia arkusz Excel danymi, ustawiając nagłówki i wartości.
 *
 * @param sheet - Arkusz Excel do wypełnienia.
 * @param headers - Nagłówki kolumn.
 * @param data - Dane do zapisania.
 * @param startRow - Początkowy numer wiersza (domyślnie 1).
 */
function populateSheetWithData(
    sheet: ExcelScript.Worksheet,
    headers: string[],
    data: (string | number)[][],
    startRow: number = 1
): void {
    const endColumn = getExcelColumnName(headers.length);
    if (startRow === 1) {
        sheet.getRange(`A1:${endColumn}1`).setValues([headers]);
    }
    const endRow = startRow + data.length - 1;
    sheet.getRange(`A${startRow}:${endColumn}${endRow}`).setValues(data);
}

/**
 * Wylicza nazwę kolumny w Excelu (np. A, AA) na podstawie indeksu.
 *
 * @param index - Indeks kolumny (1 dla "A", 27 dla "AA").
 * @returns Nazwa kolumny.
 */
function getExcelColumnName(index: number): string {
    let columnName = '';
    while (index > 0) {
        const remainder = (index - 1) % 26;
        columnName = String.fromCharCode(65 + remainder) + columnName;
        index = Math.floor((index - 1) / 26);
    }
    return columnName;
}

/**
 * Dodaje linię powiązaną z adresem IP do mapy serwerów.
 *
 * @param serverMap - Mapa adresów IP i powiązanych linii.
 * @param ip - Adres IP serwera.
 * @param lineNumber - Numer linii.
 */
function addLineToServerMap(serverMap: Map<string, Set<string>>, ip: string, lineNumber: string) {
    if (!serverMap.has(ip)) {
        serverMap.set(ip, new Set());
    }
    serverMap.get(ip)?.add(lineNumber);
}

/**
 * Generuje unikalne ID dla połączenia.
 * @returns Unikalny identyfikator.
 */
function generateUniqueId(): string {
    return `${Date.now()}_${Math.random().toString(36).substring(2, 10)}`;
}