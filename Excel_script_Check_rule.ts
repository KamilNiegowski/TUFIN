function main(workbook: ExcelScript.Workbook) {
    // Pobierz arkusze
    const sheetP2 = workbook.getWorksheet("P2 Unused CP DMZ rules");
    const sheetReport = workbook.getWorksheet("Rule_report_2025-01-16");

    // Pobierz zakresy danych
    const dataP2 = sheetP2.getUsedRange().getValues();
    const dataReport = sheetReport.getUsedRange().getValues();

    // Iteracja przez wiersze arkusza "P2 Unused CP DMZ rules"
    for (let i = 1; i < dataP2.length; i++) { // Zakładam, że pierwszy wiersz to nagłówki
        const p2Source = dataP2[i][0]?.toString().split(" ").sort().join(" "); // Źródło (A)
        const p2Destination = dataP2[i][1]?.toString().split(" ").sort().join(" "); // Cel (B)
        const p2Policy = dataP2[i][2]; // Polityka (C)

        let matchFound = false;

        // Iteracja przez wiersze arkusza "Rule_report_2025-01-16"
        for (let j = 1; j < dataReport.length; j++) {
            const reportSource = dataReport[j][0]?.toString().split(" ").sort().join(" "); // Źródło (A)
            const reportDestination = dataReport[j][1]?.toString().split(" ").sort().join(" "); // Cel (B)
            const reportPolicy = dataReport[j][2]; // Polityka (C)
            const reportValue = dataReport[j][3]; // Wartość do wstawienia (D)

            // Sprawdzenie, czy wszystkie warunki są spełnione
            if (
                p2Source === reportSource &&
                p2Destination === reportDestination &&
                p2Policy === reportPolicy
            ) {
                // Jeśli dopasowanie znalezione, wstaw wartość z Rule_report do arkusza P2
                sheetP2.getCell(i, 3).setValue(reportValue); // Wstaw w kolumnie D arkusza P2
                matchFound = true;
                break; // Wyjdź z pętli, jeśli dopasowanie znalezione
            }
        }

        // Jeśli brak dopasowania, wstaw "BRAK"
        if (!matchFound) {
            sheetP2.getCell(i, 3).setValue("BRAK");
        }
    }
}
