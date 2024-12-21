function main(workbook: ExcelScript.Workbook) {
    const sheetActualRule = workbook.getWorksheet("ACTUAL RULE");
    const sheetServers = workbook.getWorksheet("Servers") || workbook.addWorksheet("Servers");
    const sheetServices = workbook.getWorksheet("Services") || workbook.addWorksheet("Services");
    const sheetConnections = workbook.getWorksheet("Connections") || workbook.addWorksheet("Connections");

    const actualRuleData = sheetActualRule.getUsedRange().getValues();
    const {uniqueServers, uniqueServices, connectionsData} = processActualRuleData(actualRuleData);

    populateSheetWithData(sheetServers, ["ID", "name", "details", "line"], formatServersData(uniqueServers));

    const startRowForServices = 237;
    const initialServiceID = 16392;
    const servicesData = Array.from(uniqueServices).map((service, index) => [initialServiceID + index, service]);
    populateSheetWithData(sheetServices, ["ID", "name"], servicesData, startRowForServices);

    populateSheetWithData(sheetConnections, ["ID", "source IDs", "destination IDs", "service IDs", "line"], connectionsData);
}

function processActualRuleData(actualRuleData: (string | number)[][]) {
    const uniqueServers = new Map<string, Set<string>>();
    const uniqueServices = new Set<string>();
    const connectionsData: (string | number)[][] = [];

    for (let i = 1; i < actualRuleData.length; i++) {
        const [sourceIPCell, destinationIPCell, serviceCell, line] = actualRuleData[i];
        const sourceIPs = (sourceIPCell as string).split("\n");
        const destinationIPs = (destinationIPCell as string).split("\n");
        const services = (serviceCell as string).split("\n");

        sourceIPs.forEach(ip => addLineToServerMap(uniqueServers, ip, line as string));
        destinationIPs.forEach(ip => addLineToServerMap(uniqueServers, ip, line as string));
        services.forEach(service => uniqueServices.add(service));
    }

    return {uniqueServers, uniqueServices, connectionsData};
}

function addLineToServerMap(serverMap: Map<string, Set<string>>, ip: string, line: string) {
    if (!serverMap.has(ip)) {
        serverMap.set(ip, new Set());
    }
    serverMap.get(ip)?.add(line);
}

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

function formatIPDetails(ip: string): string {
    if (ip.startsWith("net_")) {
        return ip.slice(4).replace(/_/g, "/");
    } else if (isIPAddress(ip)) {
        return ip;
    }
    return ip;
}

function isIPAddress(ip: string): boolean {
    const ipPattern = /^(\d{1,3}\.){3}\d{1,3}$/;
    return ipPattern.test(ip);
}

function findIPID(ip: string, serversData: (string | number)[][]): number {
    const row = serversData.find(server => server[1] === ip);
    return row ? (row[0] as number) : 0;
}

function findServiceID(service: string, servicesData: (string | number)[][]): number {
    const row = servicesData.find(srv => srv[1] === service);
    return row ? (row[0] as number) : 0;
}