function main(workbook: ExcelScript.Workbook) {
    const sheetP2 = workbook.getWorksheet("P2 Unused CP DMZ rules");
    const sheetReport = workbook.getWorksheet("Rule_report_2025-01-16");

    const dataP2 = sheetP2.getUsedRange().getValues();
    const dataReport = sheetReport.getUsedRange().getValues();

    console.log(`Liczba wierszy w P2: ${dataP2.length}, w Rule_report: ${dataReport.length}`);

    // Funkcja do przetwarzania danych
    const cleanAndSplit = (input: string): string[] => {
        if (!input) return [];
        return input
            .replace(/&nbsp;/g, "") // Usuń twarde spacje
            .replace(/\s+/g, "") // Usuń wszystkie spacje
            .split("<br>") // Rozdziel na podstawie <br>
            .map((item) => item.trim()) // Usuń nadmiarowe spacje
            .sort(); // Posortuj dla spójności
    };

    for (let i = 1; i < dataP2.length; i++) {
        const p2SourceRaw = dataP2[i][6]?.toString() || ""; // Source w P2 (kolumna G = indeks 6)
        const p2DestinationRaw = dataP2[i][7]?.toString() || ""; // Destination w P2 (kolumna H = indeks 7)

        const p2Source = cleanAndSplit(p2SourceRaw); // Normalizacja Source
        const p2Destination = cleanAndSplit(p2DestinationRaw); // Normalizacja Destination

        console.log(`P2 row ${i}: Source: ${p2Source.join(", ")}, Destination: ${p2Destination.join(", ")}`);

        let matchFound = false;

        // Znajdź wszystkie wiersze w Rule_report z pasującym Source
        const matchingRows = dataReport.filter((row) => {
            const reportSourceRaw = row[6]?.toString() || ""; // Source w Rule_report (kolumna G = indeks 6)
            const reportSource = cleanAndSplit(reportSourceRaw);
            return JSON.stringify(reportSource) === JSON.stringify(p2Source); // Porównaj Source
        });

        console.log(`Found ${matchingRows.length} matching rows for Source: ${p2Source.join(", ")}`);

        // Przejdź przez znalezione wiersze i sprawdź Destination
        for (const row of matchingRows) {
            const reportDestinationRaw = row[7]?.toString() || ""; // Destination w Rule_report (kolumna H = indeks 7)
            const reportDestination = cleanAndSplit(reportDestinationRaw);
            const reportID = row[5]?.toString() || ""; // ID on Device w Rule_report (kolumna 5 = indeks 5)

            if (JSON.stringify(reportDestination) === JSON.stringify(p2Destination)) {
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
