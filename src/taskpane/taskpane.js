/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global console, document, Excel, Office */

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("compare").onclick = compareSheets;
    document.getElementById("refresh").onclick = loadSheets;
    
    // Initialize settings section
    initializeSettings();
    
    // Run the test to verify cell reference calculations
    testCellReference();
    testCellComparisonLogic();
    
    loadSheets();
  }
});

function getCellReference(col, row) {
  let colRef = '';
  let colNum = col + 1; // Convert to 1-based for easier calculation
  
  while (colNum > 0) {
    colNum--; // Adjust to 0-based for this iteration
    colRef = String.fromCharCode(65 + (colNum % 26)) + colRef;
    colNum = Math.floor(colNum / 26);
  }
  return colRef + (row + 1);
}

// Test function to verify cell reference calculations
function testCellReference() {
  const testCases = [
    { col: 0, row: 0, expected: "A1" },
    { col: 1, row: 0, expected: "B1" },
    { col: 2, row: 0, expected: "C1" },
    { col: 0, row: 1, expected: "A2" },
    { col: 1, row: 1, expected: "B2" },
    { col: 2, row: 2, expected: "C3" },
    { col: 25, row: 0, expected: "Z1" },
    { col: 26, row: 0, expected: "AA1" },
    { col: 27, row: 0, expected: "AB1" },
    { col: 51, row: 0, expected: "AZ1" },
    { col: 52, row: 0, expected: "BA1" },
    { col: 701, row: 0, expected: "ZZ1" },
    { col: 702, row: 0, expected: "AAA1" }
  ];
  
  console.log("Testing getCellReference function:");
  let allPassed = true;
  
  testCases.forEach(testCase => {
    const result = getCellReference(testCase.col, testCase.row);
    const passed = result === testCase.expected;
    console.log(`getCellReference(${testCase.col}, ${testCase.row}) = "${result}" (expected: "${testCase.expected}") - ${passed ? "PASS" : "FAIL"}`);
    if (!passed) allPassed = false;
  });
  
  console.log(`Overall: ${allPassed ? "ALL TESTS PASSED" : "SOME TESTS FAILED"}`);
  return allPassed;
}

// Helper function to get cell value at an absolute position from a values array
function getCellValueAtAbsolutePosition(values, startRow, startCol, absRow, absCol) {
  // Convert absolute position to relative position in the values array
  const relRow = absRow - startRow;
  const relCol = absCol - startCol;
  
  // Check if the position is within the bounds of the values array
  if (relRow < 0 || relRow >= values.length || 
      relCol < 0 || (values[0] && relCol >= values[0].length)) {
    return ""; // Cell is outside the used range of this sheet
  }
  
  // Return the value if it exists, otherwise return empty string
  return (values[relRow] && values[relRow][relCol] !== undefined) ? values[relRow][relCol] : "";
}

// Test function to verify cell comparison logic with sample data
function testCellComparisonLogic() {
  console.log("\nTesting FIXED cell comparison logic:");
  
  // Simulate two sheets with different starting positions
  // Sheet1: Data starts at B2 (rowIndex=1, columnIndex=1)
  // Sheet2: Data starts at A1 (rowIndex=0, columnIndex=0)
  const startRow1 = 1, startCol1 = 1; // Sheet1 starts at B2
  const startRow2 = 0, startCol2 = 0; // Sheet2 starts at A1
  
  // Sample data (2x2 arrays)
  const values1 = [
    ["Sheet1_B2", "Sheet1_C2"], // Row 0 of array = B2, C2 in worksheet
    ["Sheet1_B3", "Sheet1_C3"]  // Row 1 of array = B3, C3 in worksheet
  ];
  
  const values2 = [
    ["Sheet2_A1", "Sheet2_B1"], // Row 0 of array = A1, B1 in worksheet
    ["Sheet2_A2", "Sheet2_B2"]  // Row 1 of array = A2, B2 in worksheet
  ];
  
  console.log("Sheet1 data (starting at B2):", values1);
  console.log("Sheet2 data (starting at A1):", values2);
  
  // Determine the comparison area (from min start to max end)
  const minStartRow = Math.min(startRow1, startRow2);
  const minStartCol = Math.min(startCol1, startCol2);
  
  const endRow1 = startRow1 + values1.length - 1;
  const endCol1 = startCol1 + (values1[0] ? values1[0].length : 0) - 1;
  const endRow2 = startRow2 + values2.length - 1;
  const endCol2 = startCol2 + (values2[0] ? values2[0].length : 0) - 1;
  
  const maxEndRow = Math.max(endRow1, endRow2);
  const maxEndCol = Math.max(endCol1, endCol2);
  
  console.log(`\nComparison area: From row ${minStartRow} to ${maxEndRow}, col ${minStartCol} to ${maxEndCol}`);
  
  // Test the FIXED comparison logic - compare same absolute positions
  console.log("\nComparing same absolute positions (A1 with A1, B2 with B2, etc.):");
  for (let absRow = minStartRow; absRow <= maxEndRow; absRow++) {
    for (let absCol = minStartCol; absCol <= maxEndCol; absCol++) {
      // Get values from each sheet at this absolute position
      const val1 = getCellValueAtAbsolutePosition(values1, startRow1, startCol1, absRow, absCol);
      const val2 = getCellValueAtAbsolutePosition(values2, startRow2, startCol2, absRow, absCol);
      
      const cellRef = getCellReference(absCol, absRow);
      
      console.log(`${cellRef}: Sheet1 ('${val1}') vs Sheet2 ('${val2}')`);
    }
  }
  
  console.log("\nThis test demonstrates that the FIXED implementation:");
  console.log("1. Compares cells at the SAME ABSOLUTE positions (A1 with A1, B2 with B2)");
  console.log("2. Correctly handles different range starting positions");
  console.log("3. Shows empty strings for cells outside a sheet's used range");
}

function onSheet1Change() {
  const sheet1Select = document.getElementById("sheet1");
  const sheet2Select = document.getElementById("sheet2");
  
  const sheet1Index = sheet1Select.selectedIndex;
  const sheet2Options = sheet2Select.options;
  
  // If there's a next item available (not the last item)
  if (sheet1Index < sheet2Options.length - 1) {
    sheet2Select.selectedIndex = sheet1Index + 1;
  }
  // If there's no next item, don't change Sheet2
}

function initializeSettings() {
  const settingsHeader = document.getElementById("settings-header");
  const settingsContent = document.getElementById("settings-content");
  const settingsToggle = document.getElementById("settings-toggle");
  
  // Set initial state (expanded by default)
  let isExpanded = true;
  
  // Toggle settings visibility
  settingsHeader.addEventListener("click", () => {
    isExpanded = !isExpanded;
    
    if (isExpanded) {
      settingsContent.classList.remove("collapsed");
      settingsToggle.textContent = "▼";
    } else {
      settingsContent.classList.add("collapsed");
      settingsToggle.textContent = "▶";
    }
  });
}

async function loadSheets() {
  try {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");

      await context.sync();

      const sheet1Select = document.getElementById("sheet1");
      const sheet2Select = document.getElementById("sheet2");

      sheet1Select.innerHTML = "";
      sheet2Select.innerHTML = "";

      sheets.items.forEach(sheet => {
        const option1 = document.createElement("option");
        option1.value = sheet.name;
        option1.text = sheet.name;
        sheet1Select.appendChild(option1);

        const option2 = document.createElement("option");
        option2.value = sheet.name;
        option2.text = sheet.name;
        sheet2Select.appendChild(option2);
      });
    });
  } catch (error) {
    console.error(error);
  }
}

async function focusCell(sheetName, cellRef) {
try {
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(sheetName);
    sheet.activate();
    const range = sheet.getRange(cellRef);
    range.select();
    await context.sync();
  });
} catch (error) {
  console.error("Error focusing cell:", error);
}
}

export async function compareSheets() {
  try {
    const sheet1Name = document.getElementById("sheet1").value;
    const sheet2Name = document.getElementById("sheet2").value;
    const resultsDiv = document.getElementById("results");

    if (!sheet1Name || !sheet2Name) {
      resultsDiv.innerHTML = "Please select two sheets.";
      return;
    }

    if (sheet1Name === sheet2Name) {
      resultsDiv.innerHTML = "Please select different sheets.";
      return;
    }

    await Excel.run(async (context) => {
      const sheet1 = context.workbook.worksheets.getItem(sheet1Name);
      const sheet2 = context.workbook.worksheets.getItem(sheet2Name);

      const range1 = sheet1.getUsedRange();
      const range2 = sheet2.getUsedRange();

      range1.load("values, address, rowIndex, columnIndex");
      range2.load("values, address, rowIndex, columnIndex");

      await context.sync();

      const values1 = range1.values;
      const values2 = range2.values;
      
      // Get the actual starting positions of the used ranges
      const startRow1 = range1.rowIndex;
      const startCol1 = range1.columnIndex;
      const startRow2 = range2.rowIndex;
      const startCol2 = range2.columnIndex;
      
      // Log the range information for debugging
      console.log(`Sheet1 (${sheet1Name}): Range starts at row ${startRow1}, col ${startCol1}, address: ${range1.address}`);
      console.log(`Sheet2 (${sheet2Name}): Range starts at row ${startRow2}, col ${startCol2}, address: ${range2.address}`);

      let differences = [];
      
      // Determine the overall comparison area - the intersection of both sheets' used ranges
      // We'll compare from the minimum start positions to the maximum end positions
      const minStartRow = Math.min(startRow1, startRow2);
      const minStartCol = Math.min(startCol1, startCol2);
      
      const endRow1 = startRow1 + values1.length - 1;
      const endCol1 = startCol1 + (values1[0] ? values1[0].length : 0) - 1;
      const endRow2 = startRow2 + values2.length - 1;
      const endCol2 = startCol2 + (values2[0] ? values2[0].length : 0) - 1;
      
      const maxEndRow = Math.max(endRow1, endRow2);
      const maxEndCol = Math.max(endCol1, endCol2);
      
      console.log(`Comparison area: From row ${minStartRow} to ${maxEndRow}, col ${minStartCol} to ${maxEndCol}`);

      // Iterate through the entire comparison area
      for (let absRow = minStartRow; absRow <= maxEndRow; absRow++) {
        for (let absCol = minStartCol; absCol <= maxEndCol; absCol++) {
          // Get values from each sheet at this absolute position
          const val1 = getCellValueAtAbsolutePosition(values1, startRow1, startCol1, absRow, absCol);
          const val2 = getCellValueAtAbsolutePosition(values2, startRow2, startCol2, absRow, absCol);
          
          // Check if we should treat 0 as empty
          const treatZeroAsEmpty = document.getElementById("treatZeroAsEmpty").checked;
          
          // Apply the "treat 0 as empty" rule if checked
          const processedVal1 = treatZeroAsEmpty && (val1 === 0 || val1 === "0") ? "" : val1;
          const processedVal2 = treatZeroAsEmpty && (val2 === 0 || val2 === "0") ? "" : val2;

          if (processedVal1 !== processedVal2) {
            // Generate cell reference for this absolute position
            const cellRef = getCellReference(absCol, absRow);
            
            // Log the comparison details for debugging
            console.log(`Comparing absolute position ${cellRef}: Sheet1 ('${val1}') vs Sheet2 ('${val2}')`);
            console.log(`Processed values: Sheet1 ('${processedVal1}') vs Sheet2 ('${processedVal2}')`);
            
            differences.push({
              cellRef,
              val1: processedVal1,
              val2: processedVal2
            });
            if (differences.length > 100) break;
          }
        }
        if (differences.length > 100) break;
      }

      if (differences.length === 0) {
        resultsDiv.innerHTML = "No differences found.";
      } else {
        const html = differences.map(diff => `<li>
          <span class="cell-ref">${diff.cellRef}:</span>
          <span class="diff-val" data-cell="${diff.cellRef}" data-sheet="${sheet1Name}">'${diff.val1}'</span>
          vs
          <span class="diff-val" data-cell="${diff.cellRef}" data-sheet="${sheet2Name}">'${diff.val2}'</span>
          </li>`).join("");
        resultsDiv.innerHTML = `<h3>Differences (max. 100):</h3><ul>${html}</ul>`;

        // Add click handlers for val1 spans
        const val1Spans = resultsDiv.querySelectorAll('.diff-val');
        val1Spans.forEach(span => {
          span.style.cursor = 'pointer';
          span.style.color = '#0078d7';
          span.addEventListener('click', async (e) => {
            e.stopPropagation();
            const sheet = span.dataset.sheet;
            const cell = span.dataset.cell;
            await focusCell(sheet, cell);
          });
        });
      }
    });
  } catch (error) {
    console.error(error);
    document.getElementById("results").innerHTML = "Error comparing sheets: " + error.message;
  }
}
