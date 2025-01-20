// Zapisz unikalne adresy w arkuszu Servers
const serversData: (string | number)[][] = [];
const existingServers = sheetServers.getUsedRange()?.getValues() || [];

// Pobierz już istniejące adresy z arkusza Servers
const existingIPs = new Set(existingServers.map(row => row[2])); // Kolumna "details" (indeks 2)

uniqueServers.forEach((lines, ip) => {
    const details = formatIPDetails(ip);

    // Dodaj tylko nowe adresy IP, jeśli nie istnieją w "details"
    if (!existingIPs.has(details)) {
        serversData.push([serversData.length + 1, ip, details, 18]); // Dodaj member id = 18
        existingIPs.add(details);
    }
});

// Zapis do arkusza Servers
sheetServers.getRange("A1:D1").setValues([["ID", "name", "details", "member id"]]);
sheetServers.getRange(`A2:D${serversData.length + 1}`).setValues(serversData);

// Przetwarzanie usług (Services)
const servicesData: (string | number)[][] = [];
const existingServices = sheetServices.getUsedRange()?.getValues() || [];
const existingServiceDetails = new Set(existingServices.map(row => row[2])); // Kolumna "details" (indeks 2)

uniqueServices.forEach(service => {
    const details = formatServiceDetails(service);

    // Dodaj tylko nowe usługi, jeśli ich `details` jeszcze nie istnieje
    if (!existingServiceDetails.has(details)) {
        servicesData.push([initialServiceID + servicesData.length, service, details]);
        existingServiceDetails.add(details);
    }
});

// Zapis do arkusza Services
sheetServices.getRange("A1:C1").setValues([["ID", "name", "details"]]);
sheetServices.getRange(`A${startRowForServices}:C${startRowForServices + servicesData.length - 1}`).setValues(servicesData);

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
