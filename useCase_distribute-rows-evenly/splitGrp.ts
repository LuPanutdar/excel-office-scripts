function main(workbook: ExcelScript.Workbook) {
	//let selectedSheet = workbook.getActiveWorksheet();
	let sourceSheet = workbook.getWorksheet("Data");
	// Get the working range.
	let usedRange = workbook.getWorksheet("Data").getUsedRange();
	// Save the values locally to avoid repeatedly asking the workbook.
	let usedRangeValues = usedRange.getValues();
	// Get row count
	let rowCount = usedRange.getRowCount();

	let sourceCopyRow = 1;
	let sourceCopyRowRange =`${sourceCopyRow}:${sourceCopyRow}`;
	let targetPasteRow1 = 1;
	let targetPasteRowRange1 = `${targetPasteRow1}:${targetPasteRow1}`;
	let targetPasteRow2 = 1;
	let targetPasteRowRange2 = `${targetPasteRow2}:${targetPasteRow2}`;
	let targetPasteRow3 = 1;
	let targetPasteRowRange3 = `${targetPasteRow3}:${targetPasteRow3}`;

	//console.log(rowCount);

	// Sort the range on work sheet by Global_Sales
	sourceSheet.getRange(`I1:I${rowCount}`).getSort().apply([{ key: 0, ascending: false }], false, true, ExcelScript.SortOrientation.rows); 
	/*
	// Sort the range range I2:I1569 on selectedSheet
	selectedSheet.getRange("I2:I1569").getSort().apply([{ key: 0, ascending: false }], false, true, ExcelScript.SortOrientation.rows);
	*/

	// 1. Create a new sheet
	let newSheet1 = workbook.addWorksheet();
	let newSheet2 = workbook.addWorksheet();
	let newSheet3 = workbook.addWorksheet();
	// 2. Get its automatically assigned name (e.g., "Sheet2")
	let sheetName1 = newSheet1.getName();
	let sheetName2 = newSheet2.getName();
	let sheetName3 = newSheet3.getName();
	let targetSheet1 =workbook.getWorksheet(sheetName1);
	let targetSheet2 = workbook.getWorksheet(sheetName2);
	let targetSheet3 = workbook.getWorksheet(sheetName3);

	// Header
	targetSheet1.getRange("1:1").copyFrom(sourceSheet.getRange("1:1"), ExcelScript.RangeCopyType.all, false, false);
	targetSheet2.getRange("1:1").copyFrom(sourceSheet.getRange("1:1"), ExcelScript.RangeCopyType.all, false, false);
	targetSheet3.getRange("1:1").copyFrom(sourceSheet.getRange("1:1"), ExcelScript.RangeCopyType.all, false, false);

	for(let nRow =2; nRow <= rowCount; nRow++){
		
		sourceCopyRowRange = `${nRow}:${nRow}`;
		if(nRow %3 == 1) {
			targetPasteRow1++;
			targetPasteRowRange1 = `${targetPasteRow1}:${targetPasteRow1}`;
			targetSheet1.getRange(targetPasteRowRange1).copyFrom(sourceSheet.getRange(sourceCopyRowRange), ExcelScript.RangeCopyType.all, false, false);
		} else
		if (nRow % 3 == 2) {
			targetPasteRow2++;
			targetPasteRowRange2 = `${targetPasteRow2}:${targetPasteRow2}`;
			targetSheet2.getRange(targetPasteRowRange2).copyFrom(sourceSheet.getRange(sourceCopyRowRange), ExcelScript.RangeCopyType.all, false, false);
		} else {
			targetPasteRow3++;
			targetPasteRowRange3 = `${targetPasteRow3}:${targetPasteRow3}`;
			targetSheet3.getRange(targetPasteRowRange3).copyFrom(sourceSheet.getRange(sourceCopyRowRange), ExcelScript.RangeCopyType.all, false, false);
		}

	}


}