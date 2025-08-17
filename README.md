
# Excel Data Formatter (Dynamic Filename Version)

## Description
This Node.js script reads a specified Excel file (you can provide any file name), extracts specific columns, formats them (e.g., lowercase emails, proper case names), adds extra fields, and saves the output to `formatted_output.xlsx`.

## Requirements
- Node.js
- npm package: `xlsx`

## Setup Instructions

1. Install dependencies:
```
npm install xlsx
```

2. Run the script with your Excel file name:
```
node index.js your-file-name.xlsx
```

Example:
```
node index.js contacts_august.xlsx
```

This will generate `formatted_output.xlsx` in the same folder.

---

Developed by Firoj ✨
