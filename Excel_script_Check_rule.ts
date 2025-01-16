function main(workbook: ExcelScript.Workbook) {
    const sheetP2 = workbook.getWorksheet("P2 Unused CP DMZ rules");
    const sheetReport = workbook.getWorksheet("Rule_report_2025-01-16");

    const dataP2 = sheetP2.getUsedRange().getValues();
    const dataReport = sheetReport.getUsedRange().getValues();

    console.log(`Liczba wierszy w P2: ${dataP2.length}, w Rule_report: ${dataReport.length}`);

    for (let i = 1; i < dataP2.length; i++) {
        const p2SourceRaw = dataP2[i][5]?.toString().trim(); // Source w P2 (kolumna F)
        const p2DestinationRaw = dataP2[i][6]?.toString().trim(); // Destination w P2 (kolumna G)

        const p2Source = p2SourceRaw ? p2SourceRaw.split(" ").sort().join(" ") : "";
        const p2Destination = p2DestinationRaw ? p2DestinationRaw.split(" ").sort().join(" ") : "";

        console.log(`P2 row ${i}: Source: ${p2Source}, Destination: ${p2Destination}`);

        let matchFound = false;

        // Znajdź wszystkie wiersze w Rule_report z pasującym Source
        const matchingRows = dataReport.filter((row) => {
            const reportSourceRaw = row[5]?.toString().trim(); // Source w Rule_report (kolumna F)
            const reportSource = reportSourceRaw ? reportSourceRaw.split(" ").sort().join(" ") : "";
            return reportSource === p2Source; // Porównaj Source
        });

        console.log(`Found ${matchingRows.length} matching rows for Source: ${p2Source}`);

        // Przejdź przez znalezione wiersze i sprawdź Destination
        for (const row of matchingRows) {
            const reportDestinationRaw = row[6]?.toString().trim(); // Destination w Rule_report (kolumna G)
            const reportDestination = reportDestinationRaw ? reportDestinationRaw.split(" ").sort().join(" ") : "";
            const reportID = row[4]; // ID on Device w Rule_report (kolumna E)

            if (p2Destination === reportDestination) {
                console.log(`Match found for row ${i}. ID: ${reportID}`);
                sheetP2.getCell(i, 14).setValue(reportID); // Wstaw do kolumny O (indeks 14)
                matchFound = true;
                break;
            }
        }

        // Jeśli brak dopasowania, wstaw "BRAK"
        if (!matchFound) {
            console.log(`No match found for P2 row ${i}`);
            sheetP2.getCell(i, 14).setValue("BRAK");
        }
    }
}
