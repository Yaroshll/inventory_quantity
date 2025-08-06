const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

function updateInventory(inputFileName, location, inventoryValues) {
    // Ensure output directory exists
    const outputDir = path.join(__dirname, 'output');
    if (!fs.existsSync(outputDir)) {
        fs.mkdirSync(outputDir, { recursive: true });
    }

    // Define paths
    const inputPath = path.join(__dirname, 'input', inputFileName);
    const outputPath = path.join(outputDir, inputFileName);

    // Read the CSV file from input folder
    const workbook = XLSX.readFile(inputPath);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    
    // Convert to JSON
    const data = XLSX.utils.sheet_to_json(worksheet);
    
    // Update rows with matching location
    const updatedData = data.map(row => {
        if (row.Location === location) {
            return {
                ...row,
                Incoming: inventoryValues[0],
                Unavailable: inventoryValues[1],
                Committed: inventoryValues[2],
                Available: inventoryValues[3],
                "On hand": inventoryValues[4]
            };
        }
        return row;
    });
    
    // Convert back to worksheet
    const newWorksheet = XLSX.utils.json_to_sheet(updatedData);
    
    // Update the workbook
    workbook.Sheets[sheetName] = newWorksheet;
    
    // Write the updated file to output folder
    XLSX.writeFile(workbook, outputPath);
    
    console.log(`Inventory updated for location: ${location}`);
    console.log(`Output saved to: ${outputPath}`);
}

// Example usage:
updateInventory('inventory_export (7).csv', 'USA Products', [0, 0, 0, 5, 0]);