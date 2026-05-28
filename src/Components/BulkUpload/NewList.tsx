import * as React from "react";
import * as XLSX from "xlsx";
import tabstyles from "../TableSection/TableSection.module.scss";
import { Link } from "react-router-dom";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import styles from "../../Components/BulkUpload/NewList.module.scss";
import SuccessPopUp from "../SuccessPopUp/SuccessPopUp";
import {
  validateColumns,
  createSharePointList,
  addDataToList,
  validateUniqueIdColumn,
} from "../GlobalComponents/Function";
import { useNavigate } from "react-router-dom";
import ErrorPopup from "../ErrorComponent/ErrorPopup";
import BackSubmitButtons from "../Back_SubmitButton/BackSubmitButton";
import { useEffect } from "react";

interface INewListProps {
  context: WebPartContext;
}

const NewList: React.FC<INewListProps> = ({ context }) => {
  const [tableData, setTableData] = React.useState<string[][]>([]);
  const [tableHeaders, setTableHeaders] = React.useState<string[]>([]);
  const [columnTypes, setColumnTypes] = React.useState<string[]>([]);
  const [selectedColumnIndex, setSelectedColumnIndex] = React.useState<
    number | null
  >(null);
  const [listName, setListName] = React.useState<string>("");
  const [showTable, setShowTable] = React.useState(true);
  const [showButtons, setShowButtons] = React.useState(false);
  const [showSuccessPopup, setShowSuccessPopup] = React.useState(false);
  const [popupMessage, setPopupMessage] = React.useState("");
  const [isDialogVisible, setIsDialogVisible] = React.useState(false);
  const [showSuccessIcon, setShowSuccessIcon] = React.useState(true);
  const [isPopupOpen, setIsPopupOpen] = React.useState(false);
  const [errorPopupMessage, setErrorPopupMessage] = React.useState("");
  const [searchTerm, setSearchTerm] = React.useState<string>("");
  const [sheetNames, setSheetNames] = React.useState<string[]>([]);
  const [selectedSheet, setSelectedSheet] = React.useState<string>("");

  const [serverRelativeURL, setServerRelativeURL] = React.useState<string>("");
  const fileInputRef = React.useRef<HTMLInputElement | null>(null);
  const navigate = useNavigate();

  useEffect(() => {
    const fetchServerRelativeURL = async () => {
      try {
        const response = await fetch(
          `${context.pageContext.web.absoluteUrl}/_api/web`,
          {
            method: "GET",
            headers: { Accept: "application/json;odata=verbose" },
          }
        );
        const data = await response.json();
        setServerRelativeURL(data.d.ServerRelativeUrl);
      } catch (error) {
        console.error("Error fetching server relative URL:", error);
      }
    };
    void fetchServerRelativeURL();
  }, [context.pageContext.web.absoluteUrl]);

const TYPE_THRESHOLD = 0.7; // 70%

const isEmpty = (v: any) =>
  v === null || v === undefined || String(v).trim() === "";

// Excel serial date check
const looksLikeExcelSerialDate = (v: any) =>
  typeof v === "number" && v > 25569 && v < 60000;

// Date string detection (MM/DD/YYYY / DD-MM-YYYY / ISO etc.)
const looksLikeDateString = (v: any) => {
  if (typeof v !== "string") return false;
  const s = v.trim();

  // Reject values containing letters *unless* they clearly contain month names
  if (/[A-Za-z]/.test(s) && !/(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)/i.test(s)) {
    return false; // <-- THIS FIXES "F4", "A12", etc.
  }

  // Match ISO date: yyyy-mm-dd or yyyy/mm/dd
  if (/^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}$/.test(s)) return true;

  // DateTime format yyyy-mm-dd hh:mm:ss or with T separator
  if (/^\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}(:\d{2})?$/.test(s)) return true;

  // dd/mm/yyyy or mm/dd/yyyy
  if (/^\d{1,2}[\/-]\d{1,2}[\/-]\d{4}$/.test(s)) return true;

  // "12 Jan 2025" or "Jan 12, 2025"
  if (/^\d{1,2}\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)\s+\d{2,4}$/i.test(s)) return true;
  if (/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)\s+\d{1,2},\s*\d{2,4}$/i.test(s)) return true;

  return false; // Everything else is NOT a date
};


// Proper currency detection including ₹
const looksLikeCurrency = (v: any) => {
  if (typeof v !== "string") return false;
  return /^[\s]*[$€£₹]\s*\d[\d,]*(\.\d+)?\s*$/i.test(v.trim());
};

// Pure numeric detection (no letters)
const looksLikePureNumber = (v: any) => {
  if (typeof v === "number") return Number.isFinite(v);
  if (typeof v !== "string") return false;
  const s = v.trim().replace(/,/g, "");
  return s !== "" && !isNaN(Number(s));
};

// Multi-line or long text detection
const looksLikeMultiline = (v: any) =>
  typeof v === "string" && (v.includes("\n") || v.length > 255);

const inferColumnType = (values: any[]): string => {
  const nonEmpty = values.filter(v => !isEmpty(v));
  if (nonEmpty.length === 0) return "Single line of text";

  let multi = 0, date = 0, currency = 0, num = 0, text = 0;

  nonEmpty.forEach(v => {
    if (looksLikeMultiline(v)) { multi++; return; }
    if (looksLikeCurrency(v)) { currency++; return; }
    if (looksLikeExcelSerialDate(v) || looksLikeDateString(v)) { date++; return; }
    if (looksLikePureNumber(v)) { num++; return; }
    text++;
  });

  const n = nonEmpty.length;

  if (multi / n >= TYPE_THRESHOLD) return "Multiple Line of text";
  if (currency / n >= TYPE_THRESHOLD) return "Currency";
  if (date / n >= TYPE_THRESHOLD) return "DateTime";

  // RULE: number + text mix → text
  if (num > 0 && text > 0) return "Single line of text";

  if (num / n >= TYPE_THRESHOLD) return "Number";

  return "Single line of text";
};


  const siteUrl = context.pageContext.web.absoluteUrl;
  const loadSheetData = (workbook: XLSX.WorkBook, sheetName: string) => {
  // Read as 2D array (header + rows), keep raw to preserve numbers/serials
  const sheetData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
    header: 1,
    raw: true,
    defval: ""
  }) as any[][];

  if (!sheetData || sheetData.length === 0) {
    setTableHeaders([]);
    setTableData([]);
    setColumnTypes([]);
    return;
  }

  const [headers, ...rows] = sheetData;

  // Normalize rows to headers length
  const formattedRows = rows.map((row) => {
    const normalizedRow = new Array(headers.length).fill("");
    row.forEach((cell: any, index: number) => {
      if (index < headers.length) normalizedRow[index] = cell ?? "";
    });
    return normalizedRow;
  });

  setTableHeaders(headers as string[]);
  setTableData(formattedRows);

  // -------- Full-file scan for each column --------
  // Counters per column
  const nonEmptyCount: number[] = Array(headers.length).fill(0);
  const multiLineCount: number[] = Array(headers.length).fill(0);
  const dateCount: number[] = Array(headers.length).fill(0);
  const currencyCount: number[] = Array(headers.length).fill(0);
  //const numberCount: number[] = Array(headers.length).fill(0);

  for (let r = 0; r < formattedRows.length; r++) {
    const row = formattedRows[r];
    for (let c = 0; c < headers.length; c++) {
      const v = row[c];
      if (isEmpty(v)) continue;

      nonEmptyCount[c]++;

      // order matters: multiline > date > currency > number
      if (looksLikeMultiline(v)) { multiLineCount[c]++; continue; }
      if (looksLikeExcelSerialDate(v)) { dateCount[c]++; continue; }
      if (looksLikeCurrency(v)) { currencyCount[c]++; continue; }
      //if (looksLikeNumber(v)) { numberCount[c]++; continue; }
      // else treated as text implicitly
    }
  }

  // Decide type per column using thresholds on the full counts
const inferred = headers.map((_, colIndex) => {
  const columnValues = formattedRows.map(r => r[colIndex]);
  return inferColumnType(columnValues);
});

setColumnTypes(inferred);

};

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
    setSelectedColumnIndex(null);
    setShowButtons(true);

    const file = event.target.files?.[0];
    if (!file) {
      if (fileInputRef.current) fileInputRef.current.value = "";
      setTableData([]);
      setTableHeaders([]);
      setColumnTypes([]);
      setShowButtons(false);
      return;
    }

    const reader = new FileReader();
    reader.onload = (e) => {
      const data = e.target?.result;
      if (typeof data === "string" || data instanceof ArrayBuffer) {
        const workbook = XLSX.read(data, { type: "binary" });

        setSheetNames(workbook.SheetNames);
        const defaultSheet = workbook.SheetNames[0];
        setSelectedSheet(defaultSheet);
        loadSheetData(workbook, defaultSheet);
      }
    };
    reader.readAsBinaryString(file);
  };

  const filteredTableData = tableData.filter((row) =>
    Object.values(row).some((value) =>
      String(value).toLowerCase().includes(searchTerm.toLowerCase())
    )
  );

  const handleColumnTypeChange = (index: number, type: string) => {
    const newColumnTypes = [...columnTypes];
    newColumnTypes[index] = type;
    setColumnTypes(newColumnTypes);
  };

  const handleUniqueIdChange = (index: number) => {
    if (validateUniqueIdColumn(tableData, index)) {
      setSelectedColumnIndex(index);
    } else {
      setErrorPopupMessage(
        "The selected column contains duplicate values. Please select a column with unique values."
      );
      setIsPopupOpen(true);
    }
  };

  const getRequestDigest = async (): Promise<string> => {
    const response = await fetch(`${siteUrl}/_api/contextinfo`, {
      method: "POST",
      headers: { Accept: "application/json;odata=verbose" },
    });
    const data = await response.json();
    return data.d.GetContextWebInformation.FormDigestValue;
  };

  const handleDialogYes = () => {
    setShowTable(!showTable);
    setIsDialogVisible(false);
  };

  const handleDialogNo = () => setIsDialogVisible(false);

  const resetForm = () => {
    if (fileInputRef.current) fileInputRef.current.value = "";
    setTableData([]);
    setTableHeaders([]);
    setColumnTypes([]);
    setListName("");
    setShowButtons(false);
    setShowTable(true);
    setSheetNames([]);
    setSelectedSheet("");
    navigate("/newlist");
  };

  const createSharePointListWithSheet = () => {
    return createSharePointList(
      siteUrl,
      listName,
      tableHeaders,
      columnTypes,
      setErrorPopupMessage,
      setIsPopupOpen,
      getRequestDigest,
      selectedColumnIndex,
      selectedSheet
    );
  };

  return (
    <div className={styles.mainBox}>
      {showSuccessPopup && (
        <SuccessPopUp
          showSuccessPopup={showSuccessPopup}
          showSuccessIcon={showSuccessIcon}
          popupMessage={popupMessage}
          setShowSuccessPopup={setShowSuccessPopup}
          setShowSuccessIcon={setShowSuccessIcon}
          resetForm={resetForm}
        />
      )}

      {isPopupOpen && (
        <ErrorPopup
          isOpen={isPopupOpen}
          message={errorPopupMessage}
          onClose={() => setIsPopupOpen(false)}
        />
      )}

      {isDialogVisible && (
        <div className={styles.popup}>
          <div className={styles.popupContent}>
            <h2>Confirmation</h2>
            <p>Ready to proceed with validation?</p>
            <button onClick={handleDialogYes}>Yes</button>
            <button onClick={handleDialogNo}>No</button>
          </div>
        </div>
      )}

      <div className={styles.homeBtn}>
        <button>
          <Link to="/selectlisttype">
            <img
              className={styles.defaultimg}
              src={require("../../webparts/excelToSharePointListImporter/assets/BW/back_black.svg")}
              alt="Back"
            />
            <img
              className={styles.hoverimg}
              src={require("../../webparts/excelToSharePointListImporter/assets/BW/back_white.svg")}
              alt="Back Hover"
            />
          </Link>
        </button>

        <div className={styles.InnerBox}>
          <h1>Excel to SharePoint List Importer</h1>
        </div>
      </div>

      <div className={styles.homeInner}>
        {!showTable ? (
          <div className={styles["form-group"]}>
            <label htmlFor="listName">List Name:</label>
            <input
              type="text"
              id="listName"
              placeholder="Enter list name"
              value={listName}
              onChange={(e) => setListName(e.target.value)}
            />

            {tableData.length > 0 && !showTable && (
              <div className={styles.searchBox}>
                <label htmlFor="searchInput">Search:</label>
                <input
                  id="searchInput"
                  type="text"
                  placeholder="Type to search..."
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  className={styles.searchInput}
                />
              </div>
            )}
          </div>
        ) : (
          <div className={styles["form-group"]}>
            <label htmlFor="fileUpload">Upload File:</label>
            <input
              type="file"
              id="fileUpload"
              accept=".xlsx, .xls, .csv"
              onChange={handleFileUpload}
              ref={fileInputRef}
            />
            <button onClick={resetForm}>Reset</button>
          </div>
        )}

        {sheetNames.length > 1 && (
          <div className={styles["form-group"]}>
            <label htmlFor="sheetSelect">Select Sheet:</label>
            <select
              id="sheetSelect"
              value={selectedSheet}
              onChange={(e) => {
                const newSheet = e.target.value;
                setSelectedSheet(newSheet);
                const file = fileInputRef.current?.files?.[0];
                if (file) {
                  const reader = new FileReader();
                  reader.onload = (ev) => {
                    const data = ev.target?.result;
                    if (
                      typeof data === "string" ||
                      data instanceof ArrayBuffer
                    ) {
                      const workbook = XLSX.read(data, { type: "binary" });
                      loadSheetData(workbook, newSheet);
                    }
                  };
                  reader.readAsBinaryString(file);
                }
              }}
            >
              {sheetNames.map((sheet, idx) => (
                <option key={idx} value={sheet}>
                  {sheet}
                </option>
              ))}
            </select>
          </div>
        )}

        {tableData.length > 0 && (
          <div className={tabstyles.tableContainer}>
            <div className={styles.verticalTableWrapper}>
              {showTable ? (
                <table className={tabstyles.verticalTable}>
                  <thead>
                    <tr>
                      <th>Unique ID</th>
                      <th>Column Names</th>
                      <th>Column Type</th>
                      <th>Sample Data 1</th>
                      <th>Sample Data 2</th>
                    </tr>
                  </thead>
                  <tbody>
                    {tableHeaders.map((header, index) => (
                      <tr key={index}>
                        <td>
                          <input
                            type="radio"
                            name="uniqueId"
                            checked={selectedColumnIndex === index}
                            onChange={() => handleUniqueIdChange(index)}
                          />
                        </td>
                        <td>{header}</td>
                        <td>
                          <select
                            value={columnTypes[index]}
                            onChange={(e) =>
                              handleColumnTypeChange(index, e.target.value)
                            }
                          >
                            <option value="Single line of text">
                              Single line of text
                            </option>
                            <option value="Multiple Line of text">
                              Multiple Line of text
                            </option>
                            <option value="Number">Number</option>
                            <option value="Currency">Currency</option>
                            <option value="DateTime">DateTime</option>
                          </select>
                        </td>
                        <td>{tableData[0]?.[index] || ""}</td>
                        <td>{tableData[1]?.[index] || ""}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : (
                <table className={tabstyles.dataTable}>
                  <thead>
                    <tr>
                      {tableHeaders.map((header, idx) => (
                        <th key={idx}>{header}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredTableData.map((row, rowIndex) => (
                      <tr key={rowIndex}>
                        {row.map((cell, cellIndex) => (
                          <td key={cellIndex}>{cell}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        )}
      </div>

      {showButtons && (
        <BackSubmitButtons
          showButtons={showButtons}
          showTable={showTable}
          validateColumns={() =>
            validateColumns(
              tableHeaders,
              tableData,
              columnTypes,
              selectedColumnIndex,
              setErrorPopupMessage,
              setIsPopupOpen
            )
          }
          createSharePointList={createSharePointListWithSheet}
          addDataToList={() => {
            const uniqueIdColumnName =
              selectedColumnIndex !== null
                ? tableHeaders[selectedColumnIndex]
                : "";
            return addDataToList(
              tableData,
              tableHeaders,
              columnTypes,
              siteUrl,
              listName,
              uniqueIdColumnName,
              serverRelativeURL,
              getRequestDigest
            );
          }}
          setIsDialogVisible={setIsDialogVisible}
          setPopupMessage={setPopupMessage}
          setShowSuccessPopup={setShowSuccessPopup}
          setErrorPopupMessage={setErrorPopupMessage}
          setIsPopupOpen={setIsPopupOpen}
          setShowTable={setShowTable}
          setShowSuccessIcon={setShowSuccessIcon}
        />
      )}
    </div>
  );
};

export default NewList;
