function main(workbook: ExcelScript.Workbook) {
  const sheetP2 = workbook.getWorksheet("P2 Unused CP DMZ rules");
  const sheetReport = workbook.getWorksheet("Rule_report_2025-01-16");

  const dataP2 = sheetP2.getUsedRange().getValues();
  const dataReport = sheetReport.getUsedRange().getValues();

  console.log(`Liczba wierszy w P2: ${dataP2.length}, w Rule_report: ${dataReport.length}`);

  for (let i = 1; i < dataP2.length; i++) {
    const p2SourceRaw = dataP2[i][5]?.toString().trim();
    const p2DestinationRaw = dataP2[i][6]?.toString().trim();

    const p2Source = p2SourceRaw ? p2SourceRaw.split(" ").sort().join(" ") : "";
    const p2Destination = p2DestinationRaw ? p2DestinationRaw.split(" ").sort().join(" ");

    console.log(`P2 row ${i}: Source: ${p2Source}, Destination: ${p2Destination}`);

    let matchFound = false;

    for (let j = 1; j < dataReport.length; j++) {
      const reportSourceRaw = dataReport[j][5]?.toString().trim();
      const reportDestinationRaw = dataReport[j][6]?.toString().trim();
      const reportID = dataReport[j][4];

      const reportSource = reportSourceRaw ? reportSourceRaw.split(" ").sort().join(" ") : "";
      const reportDestination = reportDestinationRaw ? reportDestinationRaw.split(" ").sort().join(" ");

      console.log(`Comparing with Rule_report row ${j}: Source: ${reportSource}, Destination: ${reportDestination}, ID: ${reportID}`);

      if (p2Source === reportSource && p2Destination === reportDestination) {
        console.log(`Match found for row ${i}, Rule_report row ${j}. ID: ${reportID}`);
        sheetP2.getCell(i, 14).setValue(reportID);
        matchFound = true;
        break;
      }
    }

    if (!matchFound) {
      console.log(`No match found for P2 row ${i}`);
      sheetP2.getCell(i, 14).setValue("BRAK");
    }
  }
}
