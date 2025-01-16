function main(workbook: ExcelScript.Workbook) {
    // Pobierz arkusze
    const sheetP2 = workbook.getWorksheet("P2 Unused CP DMZ rules");
    const sheetReport = workbook.getWorksheet("Rule_report_2025-01-16");

    // Pobierz dane z obu arkuszy
    const dataP2 = sheetP2.getUsedRange().getValues();
    const dataReport = sheetReport.getUsedRange().getValues();

    // Iteruj przez wiersze arkusza P2
    for (let i = 1; i < dataP2.length; i++) { // Zakładam, że pierwszy wiersz to nagłówki
        const p2Source = dataP2[i][5]?.toString().split(" ").sort().join(" "); // Source w P2 (kolumna F)
        const p2Destination = dataP2[i][6]?.toString().split(" ").sort().join(" "); // Destination w P2 (kolumna G)

        let matchFound = false;

        // Iteruj przez wiersze arkusza Rule_report
        for (let j = 1; j < dataReport.length; j++) {
            const reportSource = dataReport[j][5]?.toString().split(" ").sort().join(" "); // Source w Rule_report (kolumna F)
            const reportDestination = dataReport[j][6]?.toString().split(" ").sort().join(" "); // Destination w Rule_report (kolumna G)
            const reportID = dataReport[j][3]; // ID on Device w Rule_report (kolumna D)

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
