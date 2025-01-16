function main(workbook: ExcelScript.Workbook) {
    const sheetP2 = workbook.getWorksheet("P2 Unused CP DMZ rules");
    const sheetReport = workbook.getWorksheet("Rule_report_2025-01-16");

    const dataP2 = sheetP2.getUsedRange().getValues();
    const dataReport = sheetReport.getUsedRange().getValues();

    console.log(`Liczba wierszy w P2: ${dataP2.length}, w Rule_report: ${dataReport.length}`);

    // Funkcja do czyszczenia, rozdzielania i sortowania danych
    const cleanAndSplit = (input: string): string[] => {
        if (!input) return [];
        return input
            .replace(/&nbsp;/g, "") // Usuń twarde spacje
            .replace(/<br>/g, " ") // Zamień <br> na spację
            .replace(/\s+/g, " ") // Usuń wielokrotne spacje
            .trim() // Usuń początkowe i końcowe spacje
            .split(" ") // Rozdziel na podstawie spacji
            .map((item) => item.trim()) // Usuń dodatkowe spacje z każdego elementu
            .sort(); // Posortuj wartości w tablicy
    };

    for (let i = 1; i < dataP2.length; i++) {
        // Sprawdź, czy kolumna O (indeks 14) jest już wypełniona
        const existingValue = dataP2[i][14]?.toString().trim();
        if (existingValue) {
            console.log(`Row ${i}: Kolumna O zawiera już wartość "${existingValue}", pomijam ten wiersz.`);
            continue; // Pomijamy ten wiersz
        }

        // Pobierz dane Source i Destination z P2
        const p2SourceRaw = dataP2[i][5]?.toString() || ""; // Source w P2 (kolumna F)
        const p2DestinationRaw = dataP2[i][7]?.toString() || ""; // Destination w P2 (kolumna G)

        const p2Source = cleanAndSplit(p2SourceRaw); // Normalizacja i sortowanie Source
        const p2Destination = cleanAndSplit(p2DestinationRaw); // Normalizacja i sortowanie Destination

        console.log(`P2 row ${i}: Source: ${p2Source.join(", ")}, Destination: ${p2Destination.join(", ")}`);

        let matchFound = false;

        // Filtruj wiersze w Rule_report, które pasują na podstawie Source
        const matchingRows = dataReport.filter((row) => {
            const reportSourceRaw = row[6]?.toString() || ""; // Source w Rule_report (kolumna F)
            const reportSource = cleanAndSplit(reportSourceRaw); // Normalizacja i sortowanie Source z Rule_report
            return JSON.stringify(reportSource) === JSON.stringify(p2Source); // Porównaj Source
        });

        console.log(`Found ${matchingRows.length} matching rows for Source: ${p2Source.join(", ")}`);

        // Przejdź przez znalezione wiersze i sprawdź Destination
        for (const row of matchingRows) {
            const reportDestinationRaw = row[7]?.toString() || ""; // Destination w Rule_report (kolumna G)
            const reportDestination = cleanAndSplit(reportDestinationRaw); // Normalizacja i sortowanie Destination z Rule_report
            const reportID = row[4]; // ID on Device w Rule_report (kolumna E)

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
