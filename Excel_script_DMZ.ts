function main(workbook: ExcelScript.Workbook) {
    const sheetActualRule = workbook.getWorksheet("ACTUAL RULE");
    const sheetServers = workbook.getWorksheet("Servers") || workbook.addWorksheet("Servers");
    const sheetServices = workbook.getWorksheet("Services") || workbook.addWorksheet("Services");
    const sheetConnections = workbook.getWorksheet("Connections") || workbook.addWorksheet("Connections");

    // Ustawienia początkowe
    const initialServiceID = 16392; // Początkowe ID dla usług
    const startRowForServices = 2; // Wiersz, od którego zaczyna się zapis w arkuszu Services

    // Pobranie danych z ACTUAL RULE
    const actualRuleData = sheetActualRule.getUsedRange().getValues();

    // Zbiór unikalnych adresów IP i portów
    const uniqueServers = new Map<string, Set<string>>(); // key: IP/name, value: Set of lines
    const uniqueServices = new Set<string>();

    // Przetwarzanie danych ACTUAL RULE
    for (let i = 1; i < actualRuleData.length; i++) {
        const sourceIPs = (actualRuleData[i][0] as string).split("\n");
        const destinationIPs = (actualRuleData[i][1] as string).split("\n");
        const services = (actualRuleData[i][2] as string).split("\n");
        const line = actualRuleData[i][3] as string;

        sourceIPs.forEach(ip => {
            if (!uniqueServers.has(ip)) {
                uniqueServers.set(ip, new Set());
            }
            uniqueServers.get(ip)?.add(line);
        });

        destinationIPs.forEach(ip => {
            if (!uniqueServers.has(ip)) {
                uniqueServers.set(ip, new Set());
            }
            uniqueServers.get(ip)?.add(line);
        });

        services.forEach(service => uniqueServices.add(service));
    }

    // Zapisz unikalne adresy w arkuszu Servers
    const serversData: (string | number)[][] = [];
    const existingServers = sheetServers.getUsedRange()?.getValues() || [];
    const existingIPs = new Set(existingServers.map(row => row[2])); // Kolumna "details" (indeks 2)

    uniqueServers.forEach((lines, ip) => {
        const details = formatIPDetails(ip);

        // Dodaj tylko nowe adresy IP, jeśli nie istnieją w "details"
        if (!existingIPs.has(details)) {
            serversData.push([serversData.length + 1, ip, details, 18]); // Dodaj member id = 18
            existingIPs.add(details);
        }
    });

    sheetServers.getRange("A1:D1").setValues([["ID", "name", "details", "member id"]]);
    sheetServers.getRange(`A2:D${serversData.length + 1}`).setValues(serversData);

    // Przetwarzanie usług (Services)
    const servicesData: (string | number)[][] = [];
    const existingServices = sheetServices.getUsedRange()?.getValues() || [];
    const existingServiceNames = new Set(existingServices.map(row => row[1])); // Kolumna "name" (indeks 1)
    const existingServiceDetails = new Set(existingServices.map(row => row[2])); // Kolumna "details" (indeks 2)

    uniqueServices.forEach(service => {
        const details = formatServiceDetails(service);

        // Najpierw sprawdź `name`, a potem `details`
        if (!existingServiceNames.has(service) && !existingServiceDetails.has(details)) {
            servicesData.push([initialServiceID + servicesData.length, service, details]);
            existingServiceNames.add(service);
            existingServiceDetails.add(details);
        }
    });

    sheetServices.getRange("A1:C1").setValues([["ID", "name", "details"]]);
    sheetServices.getRange(
        `A${startRowForServices}:C${startRowForServices + servicesData.length - 1}`
    ).setValues(servicesData);

    // Funkcja formatowania szczegółów IP
    function formatIPDetails(ip: string): string {
        if (ip.startsWith("net_")) {
            return ip.slice(4).replace(/_/g, "/");
        } else if (isIPAddress(ip)) {
            return ip;
        }
        return ip; // Zwraca IP w przypadku gdy nie jest to poprawny format
    }

    // Funkcja formatowania szczegółów usługi
    function formatServiceDetails(service: string): string {
        const tcpUdpPattern = /^(TCP|UDP)\s+(\d+)(?:-(\d+))?$/i;
        const match = service.match(tcpUdpPattern);

        if (match) {
            const protocol = match[1].toLowerCase();
            const portStart = match[2];
            const portEnd = match[3];
            return portEnd ? `${protocol}:${portStart}-${portEnd}` : `${protocol}:${portStart}`;
        }

        return service; // Zwraca oryginalną wartość, jeśli nie pasuje do wzorca
    }

    // Funkcja sprawdzająca, czy ciąg znaków to adres IP
    function isIPAddress(ip: string): boolean {
        const ipPattern = /^(\d{1,3}\.){3}\d{1,3}$/;
        return ipPattern.test(ip);
    }
}
