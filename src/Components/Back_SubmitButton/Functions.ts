


//////// METHOD TO VALIDATE THE COLUMNS ////////

export const validateColumns = async (
  tableHeaders: string[],
  tableData: any[][],
  columnTypes: string[],
  selectedColumnIndex: number | null,
  setErrorPopupMessage: (message: string) => void,
  setIsPopupOpen: (isOpen: boolean) => void
): Promise<boolean> => {
  const invalidCells: { row: string; col: string; issue: string }[] = [];

  if (selectedColumnIndex === null) {
    console.error("Validation Error: Unique ID column not selected.");
    setErrorPopupMessage("Please select a unique ID.");
    setIsPopupOpen(true);
    return false;
  }

  const specialCharPattern = /[^a-zA-Z0-9_ ]/;
  tableHeaders.forEach((header, index) => {
    if (specialCharPattern.test(header)) {
      console.warn(`Header "${header}" contains special characters.`);
      invalidCells.push({
        row: "Header",
        col: header,
        issue: "Contains special characters in header/column name",
      });
    }
  });

  tableData.forEach((row, rowIndex) => {
    columnTypes.forEach((type, colIndex) => {
      let cellValue = row[colIndex];

      if (type === "Number") {
        if (isNaN(Number(cellValue))) {
          console.warn(
            `Invalid number at row ${rowIndex + 1}, column "${tableHeaders[colIndex]}": ${cellValue}`
          );
          invalidCells.push({
            row: String(rowIndex + 1),
            col: tableHeaders[colIndex],
            issue: "Expected a number",
          });
        }
      } else if (type === "Single line of text") {
        if (typeof cellValue === "number") {
          row[colIndex] = String(cellValue);
        }

        if (cellValue === null || cellValue === undefined) {
          console.error(
            `Undefined or null value at row ${rowIndex + 1}, column "${tableHeaders[colIndex]}"`
          );
        }

        if (typeof cellValue === "string" && cellValue.length > 255) {
          console.warn(
            `Exceeded 255 characters at row ${rowIndex + 1}, column "${tableHeaders[colIndex]}" (length: ${cellValue.length})`
          );
          invalidCells.push({
            row: String(rowIndex + 1),
            col: tableHeaders[colIndex],
            issue: "Exceeded 255 character limit",
          });
        }
      }
    });
  });

  if (invalidCells.length > 0) {
    const message = `
      <strong>Invalid data found in the following cells:</strong><br/>
      ${invalidCells
        .slice(0, 5)
        .map(
          (cell) =>
            `<li>Row ${cell.row}, Column ${cell.col}: ${cell.issue}</li>`
        )
        .join("")}
      ${invalidCells.length > 5
        ? '<button id="moreErrorsButton">More Errors</button>'
        : ""
      }
    `;

    setErrorPopupMessage(message);
    setIsPopupOpen(true);

    const allErrorsMessage = `
      <strong>All Errors:</strong><br/>
      <ul>
        ${invalidCells
        .map(
          (cell) =>
            `<li>Row ${cell.row}, Column ${cell.col}: ${cell.issue}</li>`
        )
        .join("")}
      </ul>
    `;

    setTimeout(() => {
      const moreErrorsButton = document.getElementById("moreErrorsButton");
      if (moreErrorsButton) {
        moreErrorsButton.addEventListener("click", () => {
          const newTab = window.open("", "_blank");
          if (newTab) {
            newTab.document.write(`
              <html>
                <head>
                  <title>All Errors</title>
                </head>
                <body>
                  ${allErrorsMessage}
                </body>
              </html>
            `);
            newTab.document.close();
          }
        });
      }
    }, 0);

    console.error("Validation failed with the following errors:", invalidCells);
    return false;
  }

  console.log("Validation passed with no errors.");
  return true;
};

//////// METHOD TO CREATE AND MANAGE CENTRAL LIST ////////

export const ensureCentralList = async (
  siteUrl: string,
  getRequestDigest: () => Promise<string>
): Promise<boolean> => {
  const centralListName = "Excel_Importer_Central_List";

  try {
    const requestDigest = await getRequestDigest();

    // Check if central list exists
    try {
      const response = await fetch(`${siteUrl}/_api/web/lists/getbytitle('${centralListName}')`, {
        method: "GET",
        headers: {
          "Accept": "application/json;odata=verbose",
        }
      });

      if (response.ok) {
        return true; // List already exists
      }
    } catch (error) {
      // List doesn't exist, create it
    }

    // Create the central list
    const listPayload = {
      __metadata: { type: "SP.List" },
      Title: centralListName,
      BaseTemplate: 100, // Custom List
    };

    const createResponse = await fetch(`${siteUrl}/_api/web/lists`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": requestDigest,
      },
      body: JSON.stringify(listPayload),
    });

    if (!createResponse.ok) {
      throw new Error(`Error creating central list: ${createResponse.statusText}`);
    }

    // Add columns to track list information
    const columns = [
      { Title: "List_ID", FieldTypeKind: 2, EnforceUniqueValues: true, Indexed: true }, // Single line of text, unique
      { Title: "List_Name", FieldTypeKind: 2 }, // Single line of text
      { Title: "List_Description", FieldTypeKind: 3 }, // Multiple lines of text
      { Title: "Created_Date", FieldTypeKind: 4 }, // DateTime
      { Title: "List_Columns", FieldTypeKind: 3 }, // Multiple lines of text (JSON)
      { Title: "List_URL", FieldTypeKind: 11 }, // Hyperlink
      { Title: "Sheet_Name", FieldTypeKind: 2 } // Single line of text for sheet name
    ];

    for (const column of columns) {
      await fetch(
        `${siteUrl}/_api/web/lists/getbytitle('${centralListName}')/fields`,
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": requestDigest,
          },
          body: JSON.stringify({
            __metadata: { type: "SP.Field" },
            Title: column.Title,
            FieldTypeKind: column.FieldTypeKind,
            EnforceUniqueValues: column.EnforceUniqueValues || false,
            Indexed: column.Indexed || false,
          }),
        }
      );
    }

    return true;
  } catch (error) {
    console.error("Error ensuring central list exists:", error);
    return false;
  }
};

//////// METHOD TO ADD LIST TO CENTRAL LIST ////////

export const addListToCentralList = async (
  siteUrl: string,
  listName: string,
  tableHeaders: string[],
  columnTypes: string[],
  getRequestDigest: () => Promise<string>,
  uniqueIdColumn?: string, // Optional parameter for unique ID column name
  sheetName?: string // New optional parameter for sheet name
): Promise<boolean> => {
  try {
    const requestDigest = await getRequestDigest();
    const centralListName = "Excel_Importer_Central_List";

    // Get the list ID using SharePoint REST API
    const listResponse = await fetch(
      `${siteUrl}/_api/web/lists/GetByTitle('${listName}')?$select=Id`,
      {
        method: "GET",
        headers: {
          "Accept": "application/json;odata=verbose",
        },
      }
    );

    if (!listResponse.ok) {
      throw new Error(`Error getting list ID: ${listResponse.statusText}`);
    }

    const listData = await listResponse.json();
    const listId = listData.d.Id;

    // Create columns data
    const columnsData = tableHeaders.map((header, index) => ({
      name: header,
      type: columnTypes[index],
      isUniqueId: header === uniqueIdColumn
    }));

    const listItemData = {
      __metadata: { type: "SP.ListItem" },
      List_ID: listId,
      List_Name: listName,
      List_Description: `List created via BulkUpload webpart`,
      Created_Date: new Date().toISOString(),
      List_Columns: JSON.stringify(columnsData),
      List_URL: {
        '__metadata': { 'type': 'SP.FieldUrlValue' },
        'Description': listName,
        'Url': `${siteUrl}/Lists/${listName}`
      },
      Sheet_Name: sheetName || ""
    };

    // Add the list item to the central list
    const response = await fetch(
      `${siteUrl}/_api/web/lists/getbytitle('${centralListName}')/items`,
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json;odata=verbose",
          "X-RequestDigest": requestDigest,
        },
        body: JSON.stringify(listItemData),
      }
    );

    if (!response.ok) {
      throw new Error(`Error adding list to central list: ${response.statusText}`);
    }

    // Define the columns to be added to the list and default view
    const columnsToAdd = [
      { name: "List_ID", type: "Text" },
      { name: "List_Name", type: "Text" },
      { name: "List_Description", type: "Text" },
      { name: "Created_Date", type: "DateTime" },
      { name: "List_Columns", type: "Note" }, // JSON string, so use Note type
      { name: "List_URL", type: "URL" }, // URL field
      { name: "Sheet_Name", type: "Text" } // Sheet name field
    ];

    // Add each column to the list and then to the default view
    for (const column of columnsToAdd) {

      // Add the column to the default view
      const addViewFieldResponse = await fetch(
        `${siteUrl}/_api/web/lists/getbytitle('${centralListName}')/defaultview/viewfields/addviewfield('${column.name}')`,
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": requestDigest,
          },
        }
      );

      if (!addViewFieldResponse.ok) {
        console.warn(
          `Column '${column.name}' might already exist in the default view or failed to add: ${addViewFieldResponse.statusText}`
        );
      } else {
        console.log(`Successfully added column '${column.name}' to the default view.`);
      }

    }

    return true;
  } catch (error) {
    console.error("Error adding list to central list:", error);
    return false;
  }
};

//////// METHOD TO VALIDATE UNIQUE ID COLUMN ////////

export const validateUniqueIdColumn = (
  tableData: string[][],
  selectedColumnIndex: number | null
): boolean => {
  if (selectedColumnIndex === null) {
    return false;
  }

  // Get all values in the selected column
  const values = tableData.map(row => row[selectedColumnIndex]);

  // Check for duplicates
  const uniqueValues = new Set(values);
  return uniqueValues.size === values.length;
};

//////// METHOD TO CREATE LIST IN THE SHAREPOINT ////////

export const createSharePointList = async (
  siteUrl: string,
  listName: string,
  tableHeaders: string[],
  columnTypes: string[],
  setErrorPopupMessage: (message: string) => void,
  setIsPopupOpen: (isOpen: boolean) => void,
  getRequestDigest: () => Promise<string>,
  selectedColumnIndex: number | null,
  sheetName?: string // <-- new parameter
): Promise<boolean> => {

  if (!listName) {
    setErrorPopupMessage("Please provide a list name.");
    setIsPopupOpen(true);
    return false;
  }

  if (selectedColumnIndex === null) {
    setErrorPopupMessage("Please select a unique ID column.");
    setIsPopupOpen(true);
    return false;
  }

  try {
    // First ensure central list exists
    const centralListExists = await ensureCentralList(siteUrl, getRequestDigest);
    if (!centralListExists) {
      throw new Error("Failed to ensure central list exists");
    }

    const requestDigest = await getRequestDigest();

    // Create the list
    const listPayload = {
      __metadata: { type: "SP.List" },
      Title: listName,
      BaseTemplate: 100,
    };

    const response = await fetch(`${siteUrl}/_api/web/lists`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": requestDigest,
      },
      body: JSON.stringify(listPayload),
    });

    if (!response.ok) {
      const errorText = await response.text();
      console.log(`Error creating list: ${errorText}`);

      if (errorText.includes("A list, survey, discussion board, or document library with the specified title already exists in this Web site.  Please choose another title.")) {
        setErrorPopupMessage("List name already exists. Please use a different name.");
      } else {
        setErrorPopupMessage(`Error creating list: ${response.statusText}`);
      }
      setIsPopupOpen(true);
      return false;
    }

    // Add columns to the list
    for (let i = 0; i < tableHeaders.length; i++) {
      const fieldType = columnTypes[i];
      let metadataType = "SP.Field";
      let fieldTypeKind = 2;
      let additionalProperties: any = {};

      switch (fieldType) {
        case "DateTime":
          fieldTypeKind = 4;
          metadataType = "SP.FieldDateTime";
          additionalProperties = {
            DisplayFormat: 1, // Changed from 0 to 1 to show both date and time
          };
          break;
        case "Number":
          fieldTypeKind = 9;
          break;
        case "Currency":
          fieldTypeKind = 10;
          break;
        case "Single line of text":
        default:
          fieldTypeKind = 2;
      }

      // Add enforced uniqueness for the selected unique ID column
      if (i === selectedColumnIndex) {
        additionalProperties.EnforceUniqueValues = true;
        additionalProperties.Indexed = true;
      }

      await fetch(
        `${siteUrl}/_api/web/lists/getbytitle('${listName}')/fields`,
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": requestDigest,
          },
          body: JSON.stringify({
            __metadata: { type: metadataType },
            Title: tableHeaders[i],
            FieldTypeKind: fieldTypeKind,
            ...additionalProperties,
          }),
        }
      );

      await fetch(
        `${siteUrl}/_api/web/lists/getbytitle('${listName}')/defaultview/viewfields/addviewfield('${tableHeaders[i]}')`,
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": requestDigest,
          },
        }
      );
    }

    // Add the list to the central list with unique ID column information and sheet name
    const addedToCentral = await addListToCentralList(
      siteUrl,
      listName,
      tableHeaders,
      columnTypes,
      getRequestDigest,
      tableHeaders[selectedColumnIndex], // Pass the unique ID column name
      sheetName // Pass the sheet name
    );

    if (!addedToCentral) {
      throw new Error("Failed to add list to central list");
    }

    return true;
  } catch (error) {
    console.error("Error creating SharePoint list:", error);
    setErrorPopupMessage(`Error creating list: ${error.message}`);
    setIsPopupOpen(true);
    return false;
  }
};



//////// METHOD TO ADD DATA IN THE SHAREPOINT LIST ////////

export const addDataToList = async (
  tableData: any[],
  tableHeaders: string[],
  columnTypes: string[],
  siteUrl: string,
  listName: string,
  uniqueIdColumnName: string,
  serverRelativeURL: string,
  getRequestDigest: () => Promise<string>
): Promise<boolean> => {
  const requestDigest = await getRequestDigest();
  let allDataAddedSuccessfully = true;

  //  Add data to list
  const parseCurrency = (value: string | number): number => {
    if (typeof value === "string") {
      return Number(value.replace(/[^0-9.]/g, ""));
    }
    return Number(value);
  };

  const parseExcelDate = (value: any): string | null => {
    if (!value) return null;
    if (typeof value === 'string' && value.match(/^\d{4}-\d{2}-\d{2}|^\d{2}\/\d{2}\/\d{2}/)) {
      return value;
    }

    let numericValue = typeof value === 'string' ? parseFloat(value) : value;
    if (!isNaN(numericValue) && numericValue > 0) {
      if (numericValue > 60) numericValue--;

      const msPerDay = 24 * 60 * 60 * 1000;
      const baseDate = new Date('1900-01-01');
      const targetDate = new Date(baseDate.getTime() + (numericValue - 1) * msPerDay);

      const decimalPart = numericValue % 1;
      const totalMsDay = 24 * 60 * 60 * 1000;
      const milliseconds = Math.round(decimalPart * totalMsDay);
      targetDate.setMilliseconds(targetDate.getMilliseconds() + milliseconds);

      const pad = (n: number) => String(n).padStart(2, '0');
      return `${pad(targetDate.getMonth() + 1)}/${pad(targetDate.getDate())}/${String(targetDate.getFullYear()).slice(-2)} ${pad(targetDate.getHours())}:${pad(targetDate.getMinutes())}:${pad(targetDate.getSeconds())}.${String(targetDate.getMilliseconds()).padStart(3, '0')}`;
    }

    return null;
  };

  for (const row of tableData) {
    const itemPayload: Record<string, any> = {};

    tableHeaders.forEach((header, index) => {
      const internalColumnName = header
        .replace(/\s+/g, "_x0020_")
        .replace(/\//g, "_x002f_");
      const cellValue = row[index];

      if (columnTypes[index] === "Currency") {
        itemPayload[internalColumnName] = parseCurrency(cellValue);
      } else if (columnTypes[index] === "DateTime") {
        itemPayload[internalColumnName] = parseExcelDate(cellValue);
      } else {
        itemPayload[internalColumnName] = cellValue;
      }
    });



    try {
      const response = await fetch(
        `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items`,
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": requestDigest
          },
          body: JSON.stringify({
            __metadata: { type: "SP.ListItem" },
            ...itemPayload
          })
        }
      );

      if (!response.ok) {
        throw new Error(`Error adding item to list: ${response.statusText}`);
      }
    } catch (error) {
      console.error("Failed to add data to list:", error);
      allDataAddedSuccessfully = false;
    }
  }

  return allDataAddedSuccessfully;
};

