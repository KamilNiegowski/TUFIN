function main(workbook: ExcelScript.Workbook) {
    // Pobierz arkusze
    const sheetP2 = workbook.getWorksheet("P2 Unused CP DMZ rules");
    const sheetReport = workbook.getWorksheet("Rule_report_2025-01-16");

    // Pobierz dane z obu arkuszy
    const dataP2 = sheetP2.getUsedRange().getValues();
    const dataReport = sheetReport.getUsedRange().getValues();

    // Iteracja przez wiersze arkusza P2
    for (let i = 1; i < dataP2.length; i++) { // Zakładam, że pierwszy wiersz to nagłówki
        const p2SourceRaw = dataP2[i][5]?.toString().trim(); // Source w P2 (kolumna F)
        const p2DestinationRaw = dataP2[i][6]?.toString().trim(); // Destination w P2 (kolumna G)

        // Ignoruj puste pola
        const p2Source = p2SourceRaw ? p2SourceRaw.split(" ").sort().join(" ") : "";
        const p2Destination = p2DestinationRaw ? p2DestinationRaw.split(" ").sort().join(" ") : "";

        let matchFound = false;

        // Iteracja przez wiersze arkusza Rule_report
        for (let j = 1; j < dataReport.length; j++) {
            const reportSourceRaw = dataReport[j][5]?.toString().trim(); // Source w Rule_report (kolumna F)
            const reportDestinationRaw = dataReport[j][6]?.toString().trim(); // Destination w Rule_report (kolumna G)
            const reportID = dataReport[j][3]; // ID on Device w Rule_report (kolumna D)

            // Ignoruj puste pola
            const reportSource = reportSourceRaw ? reportSourceRaw.split(" ").sort().join(" ") : "";
            const reportDestination = reportDestinationRaw ? reportDestinationRaw.split(" ").sort().join(" ") : "";

            // Sprawdź, czy Source i Destination pasują
            if (p2Source === reportSource && p2Destination === reportDestination) {
                // Jeśli dopasowanie znalezione, wstaw wartość z Rule_report do kolumny O w P2
                sheetP2.getCell(i, 14).setValue(reportID); // Kolumna O (14. indeks w Excelu)
                matchFound = true;
                break; // Wyjdź z pętli, jeśli znaleziono dopasowanie
            }
        }

        // Jeśli brak dopasowania, wstaw "BRAK" w kolumnie O
        if (!matchFound) {
            sheetP2.getCell(i, 14).setValue("BRAK");
        }
    }
}
