
// Required modules
const xlsx = require('xlsx');
const fs = require('fs');
const path = require('path');

// Command-line argument se filename lena
const fileName = process.argv[2] || "source.xlsx";

if (!fs.existsSync(fileName)) {
    console.error("❌ File not found:", fileName);
    process.exit(1);
}

// Load the Excel file
const workbook = xlsx.readFile(fileName);
const sheetName = workbook.SheetNames[0];
const sourceSheet = workbook.Sheets[sheetName];

// Convert sheet to JSON
const data = xlsx.utils.sheet_to_json(sourceSheet, { defval: '' });

// Headers to extract and their new labels
const headerMapping = {
    "Email Address": "email",
    "First": "firstName",
    "Last": "lastName",
    "Address1": "address",
    "City": "city",
    "Country": "country",
    "State": "state",
    "Province": "province",
    "Zip Code/Postal Code": "postcode",
    "TelephoneNumber": "telephone",
    "Company Name": "companyname",
    "Employee Size": "companysize",
    "Revenue Size": "companyrevenue",
    "Origional Industry Type": "industry",
    "Origional Job Title": "jobtitle",
    "Contact Link": "linkedinurl__c",
    "Partner Name": "Partner Name",
    "QA Status": "QA Status",
    "Primary Reason ": "Primary Reason",
    "QA Comments": "QA Comments",
    "QA Name": "QA Name",
    "Audit Date": "Audit Date"
};

const newData = data.map(row => {
    const newRow = {};
    for (const [oldKey, newKey] of Object.entries(headerMapping)) {
        let value = row[oldKey] || "";

        // Format Email (lowercase)
        if (newKey === "email") value = value.toLowerCase();

        // Format names (proper case)
        if (["firstName", "lastName"].includes(newKey)) {
            value = value.toLowerCase().replace(/(^|\s)\S/g, l => l.toUpperCase());
        }

        // Remove unwanted chars
        if (["address", "city", "country", "state", "province"].includes(newKey)) {
            value = value.replace(/[(),\-+]/g, '');
        }

        if (newKey === "telephone") {
            value = value.replace(/[(),\-+\s]/g, '');
        }

        newRow[newKey] = value.toString().trim();
    }

    // Add new fields
    newRow["job_level__c"] = "";
    newRow["job_function__c"] = "";
    newRow["asset_downloaded__c"] = "";
    newRow["publisher_created_date__c"] = "";
    newRow["cq_response1__c"] = "";
    newRow["cq_response2__c"] = "";
    newRow["whitepaper"] = "";
    newRow["promotion_type__c"] = "";
    newRow["title_validation__c"] = "";
    newRow["WP-Status"] = "";
    newRow["Delivery-Status"] = "";
    newRow["Delivery-Date"] = "";
    newRow["Comments"] = "";
    newRow["Prepared-Date"] = "";
    newRow["Prepared-By"] = "";

    return newRow;
});

// Convert JSON to worksheet
const newSheet = xlsx.utils.json_to_sheet(newData);
const newBook = xlsx.utils.book_new();
xlsx.utils.book_append_sheet(newBook, newSheet, "FormattedData");

// Write to file
xlsx.writeFile(newBook, "formatted_output.xlsx");

console.log("✅ Data formatted and written to formatted_output.xlsx");
