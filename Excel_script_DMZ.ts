function main(workbook: ExcelScript.Workbook) {
    const sheetActualRule = workbook.getWorksheet("ACTUAL RULE");
    const sheetServers = workbook.getWorksheet("Servers") || workbook.addWorksheet("Servers");

    // Pobranie danych z ACTUAL RULE
    const actualRuleData = sheetActualRule.getUsedRange().getValues();

    // Pobranie istniejących adresów IP z arkusza Servers
    const serversData = sheetServers.getUsedRange()?.getValues() || [];
    const existingIPs = new Set<string>();
    const idColumnIndex = 4; // Kolumna z ID w arkuszu Servers (5 w Excelu = indeks 4)
    const nameColumnIndex = 1; // Kolumna "name" w arkuszu Servers (2 w Excelu = indeks 1)

    for (let i = 1; i < serversData.length; i++) {
        if (serversData[i][idColumnIndex] === 18) {
            existingIPs.add(serversData[i][nameColumnIndex] as string);
        }
    }

    // Zbiór nowych adresów IP
    const newIPs: (string | number)[][] = [];

    // Przetwarzanie danych ACTUAL RULE
    for (let i = 1; i < actualRuleData.length; i++) {
        const sourceIPs = (actualRuleData[i][0] as string).split("\n");
        const destinationIPs = (actualRuleData[i][1] as string).split("\n");

        // Dodaj adresy IP, jeśli ich jeszcze nie ma w existingIPs
        sourceIPs.forEach(ip => {
            if (!existingIPs.has(ip)) {
                newIPs.push([serversData.length + newIPs.length + 1, ip, formatIPDetails(ip), "N/A", 18]);
                existingIPs.add(ip);
            }
        });

        destinationIPs.forEach(ip => {
            if (!existingIPs.has(ip)) {
                newIPs.push([serversData.length + newIPs.length + 1, ip, formatIPDetails(ip), "N/A", 18]);
                existingIPs.add(ip);
            }
        });
    }

    // Dodaj nowe adresy IP do arkusza Servers
    if (newIPs.length > 0) {
        const startRow = serversData.length + 1;
        sheetServers.getRange(`A${startRow}:E${startRow + newIPs.length - 1}`).setValues(newIPs);
    }
}

// Funkcja formatowania szczegółów IP
function formatIPDetails(ip: string): string {
    if (ip.startsWith("net_")) {
        return ip.slice(4).replace(/_/g, "/");
    } else if (isIPAddress(ip)) {
        return ip;
    }
    return ip; // Zwraca IP w przypadku gdy nie jest to poprawny format
}

// Funkcja sprawdzająca, czy ciąg znaków to adres IP
function isIPAddress(ip: string): boolean {
    const ipPattern = /^(\d{1,3}\.){3}\d{1,3}$/;
    return ipPattern.test(ip);
}
