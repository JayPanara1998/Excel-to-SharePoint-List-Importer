import * as React from "react";
import { useState, useEffect, useRef } from "react";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
import { sp } from "@pnp/sp/presets/all";

import styles from "../../Components/BulkUpload/ExistingList.module.scss";
import * as XLSX from "xlsx";
import { Link } from "react-router-dom";
import SuccessPopUp from "../SuccessPopUp/SuccessPopUp";
import ErrorPopup from "../ErrorComponent/ErrorPopup";
import tabstyles from "../TableSection/TableSection.module.scss";

type CentralListItem = {
  List_Name: string;
  List_ID: string;            // GUID
  List_Columns: string;       // JSON string
  Sheet_Name?: string;
};

type ColumnConfig = {
  name: string;               // Display name in file
  internalName?: string;      // SP internal field name
  type?: string;              // "Text"|"Note"|"Number"|"Currency"|"DateTime"|"Boolean"|...
  isUniqueId?: boolean;
};

type ListConfig = {
  id: string;                 // list display name
  title: string;
  listId: string;             // GUID
  columns: Array<Required<ColumnConfig>>; // normalized with defaults
  sheetName: string;
};

const ExistingList: React.FC<{ siteUrl: string; context: any }> = (props) => {
  const [lists, setLists] = useState<ListConfig[]>([]);
  const [selectedList, setSelectedList] = useState<string>("");
  const [listColumns, setListColumns] = useState<string[]>([]);
  const [uniqueIdColumn, setUniqueIdColumn] = useState<string>("");
  const [fileData, setFileData] = useState<any[]>([]);
  const [sheetName, setSheetName] = useState<string>("");
  const [searchTerm, setSearchTerm] = useState<string>("");
  const [showPopup, setShowPopup] = useState<boolean>(false);
  const [isSubmitting, setIsSubmitting] = useState<boolean>(false);
  const [popupMessage, setPopupMessage] = useState<string>("");
  const [showSuccessIcon, setShowSuccessIcon] = useState<boolean>(true);
  const [isPopupOpen, setIsPopupOpen] = useState<boolean>(false);
  const [submitStatus, setSubmitStatus] = useState<{ success: number; failed: number }>({ success: 0, failed: 0 });
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  /** Configure PnP with SPFx context */
  useEffect(() => {
    if (props?.context) {
      sp.setup({ spfxContext: props.context });
    }
  }, [props?.context]);

  /** Fetch available lists from central config */
  useEffect(() => {
    const { siteUrl, context } = props;
    const listUrl = `${siteUrl}/_api/web/lists/getByTitle('Excel_Importer_Central_List')/items?$select=List_Name,List_Columns,List_ID,Sheet_Name`;

    context.spHttpClient
      .get(listUrl, SPHttpClient.configurations.v1)
      .then((res: SPHttpClientResponse) => res.json())
      .then((data: { value: CentralListItem[] }) => {
        const sorted = (data?.value ?? []).sort((a, b) => a.List_Name.localeCompare(b.List_Name));
        const mapped: ListConfig[] = sorted.map((item) => {
          const cols: ColumnConfig[] = JSON.parse(item.List_Columns || "[]");
          return {
            id: item.List_Name,
            title: item.List_Name,
            listId: item.List_ID, // GUID
            columns: cols.map((c) => ({
              name: c.name,
              internalName: c.internalName || c.name?.replace(/\s+/g, "_x0020_"),
              type: (c.type || "Text").trim(),
              isUniqueId: !!c.isUniqueId,
            })) as Array<Required<ColumnConfig>>,
            sheetName: item.Sheet_Name || "",
          };
        });
        setLists(mapped);
      })
      .catch((err: Error) => {
        console.error("Error fetching lists:", err);
      });
  }, [props]);

  /** Update column & sheet info when list changes */
  useEffect(() => {
    if (selectedList) {
      const info = lists.find((l) => l.id === selectedList);
      if (info) {
        setListColumns(info.columns.map((c) => c.name));
        const uniqueCol = info.columns.find((c) => c.isUniqueId);
        setUniqueIdColumn(uniqueCol ? uniqueCol.name : "");
        setSheetName(info.sheetName || "");
      }
    } else {
      setListColumns([]);
      setUniqueIdColumn("");
      setSheetName("");
    }
  }, [selectedList, lists]);

  /** Reset the form */
  const resetForm = () => {
    if (fileInputRef.current) fileInputRef.current.value = "";
    setSelectedList("");
    setFileData([]);
    setListColumns([]);
    setUniqueIdColumn("");
    setSubmitStatus({ success: 0, failed: 0 });
    setSearchTerm("");
  };

  const handleDropdownChange = (e: React.ChangeEvent<HTMLSelectElement>) => {
    setSelectedList(e.target.value);
    setFileData([]);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  /** Convert Excel serial date → YYYY-MM-DD (date-only) */
  const excelDateToJSDate = (serial: number): string => {
    const utc_days = Math.floor(serial - 25569);
    const utc_value = utc_days * 86400;
    const date_info = new Date(utc_value * 1000);
    const fractional_day = serial - Math.floor(serial) + 0.0000001;
    let total_seconds = Math.floor(86400 * fractional_day);
    const seconds = total_seconds % 60;
    total_seconds -= seconds;
    const hours = Math.floor(total_seconds / 3600);
    const minutes = Math.floor((total_seconds - hours * 3600) / 60);
    date_info.setHours(hours);
    date_info.setMinutes(minutes);
    date_info.setSeconds(seconds);
    return `${date_info.getFullYear()}-${(date_info.getMonth() + 1).toString().padStart(2, "0")}-${date_info
      .getDate()
      .toString()
      .padStart(2, "0")}`;
  };

  /** Handle Excel/CSV upload & parse */
  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      if (!evt.target) return;
      const data = new Uint8Array(evt.target.result as ArrayBuffer);
      const workbook = XLSX.read(data, { type: "array" });
      const uploadedSheets = workbook.SheetNames;

      if (sheetName && !uploadedSheets.includes(sheetName)) {
        setShowPopup(true);
        setPopupMessage(`Required sheet "${sheetName}" not found in file. Available: ${uploadedSheets.join(", ")}`);
        setFileData([]);
        return;
      }

      const targetSheet = sheetName || uploadedSheets[0];
      const worksheet = workbook.Sheets[targetSheet];
      const jsonData = XLSX.utils.sheet_to_json<any>(worksheet, { header: 1 });

      if (!jsonData || jsonData.length === 0) {
        setShowPopup(true);
        setPopupMessage("The selected sheet is empty.");
        setFileData([]);
        return;
      }

      const headers = (jsonData[0] as string[]) || [];
      // Validate headers: file must include all configured columns
      const valid = headers.every((h) => listColumns.includes(h));
      if (!valid) {
        setShowPopup(true);
        setPopupMessage("File headers do not match list columns.");
        setFileData([]);
        return;
      }

      // Detect date columns (Excel serials)
      const dateCols = new Set<string>();
      const sample = jsonData.slice(1, Math.min(11, jsonData.length));
      headers.forEach((h, idx) => {
        let dateCount = 0;
        for (const row of sample) {
          const val = row?.[idx];
          if (typeof val === "number" && val > 40000 && val < 60000) dateCount++;
        }
        if (sample.length > 0 && dateCount / sample.length > 0.6) dateCols.add(h);
      });

      const formatted = jsonData.slice(1).map((row) => {
        const obj: any = {};
        headers.forEach((h, idx) => {
          let val = row?.[idx];
          if (dateCols.has(h) && typeof val === "number") {
            val = excelDateToJSDate(val);
          }
          obj[h] = val ?? "";
        });
        return obj;
      });

      setFileData(formatted);
      setShowPopup(false);
    };
    reader.readAsArrayBuffer(file);
  };

  /** Helpers for current list config */
  const getSelectedListInfo = () => lists.find((l) => l.id === selectedList);



  /** Robust currency parser */
  const parseCurrency = (raw: any): number | null => {
    if (raw === null || raw === undefined) return null;
    let s = String(raw).trim();
    if (s === "") return null;

    // Negative with parentheses e.g., (1,234.50)
    let negative = false;
    if (s.startsWith("(") && s.endsWith(")")) {
      negative = true;
      s = s.slice(1, -1);
    }

    // Remove all non-numeric symbols except digits, dot, comma, minus
    s = s.replace(/[^0-9.,\-]/g, "");

    const lastDot = s.lastIndexOf(".");
    const lastComma = s.lastIndexOf(",");

    if (lastDot !== -1 && lastComma !== -1) {
      if (lastDot > lastComma) {
        // 1,234.56 -> remove commas
        s = s.replace(/,/g, "");
      } else {
        // 1.234,56 -> remove dots, make comma decimal
        s = s.replace(/\./g, "").replace(/,/g, ".");
      }
    } else {
      // Only one of them present
      if (lastComma !== -1 && lastDot === -1) {
        const parts = s.split(",");
        if (parts[parts.length - 1].length === 3) {
          // likely thousands separator
          s = s.replace(/,/g, "");
        } else {
          // decimal comma
          s = s.replace(/,/g, ".");
        }
      }
    }

    const n = Number(s);
    if (Number.isNaN(n)) return null;
    return negative ? -n : n;
  };

  /** Type-aware coercion (undefined = skip on update) */
  const coerceValue = (spType: string, raw: any) => {
    const v = raw ?? "";

    switch (spType) {
      case "Number": {
        const s = String(v).trim();
        if (s === "") return undefined;
        const n = Number(s.replace(/,/g, ""));
        return Number.isNaN(n) ? undefined : n;
      }
      case "Currency": {
        const n = parseCurrency(v);
        return n === null ? undefined : n;
      }
      case "Boolean": {
        const s = String(v).trim().toLowerCase();
        if (s === "") return undefined;
        if (["true", "yes", "1"].includes(s)) return true;
        if (["false", "no", "0"].includes(s)) return false;
        return undefined;
      }
      case "DateTime": {
        const s = String(v).trim();
        if (s === "") return undefined;
        // Excel serial support
        if (!isNaN(Number(s)) && Number(s) > 20000 && Number(s) < 60000) {
          const epoch = new Date(Date.UTC(1899, 11, 30));
          return new Date(epoch.getTime() + Number(s) * 86400000).toISOString();
        }
        const d = new Date(s);
        return Number.isNaN(d.getTime()) ? undefined : d.toISOString();
      }
      default:
        return String(v);
    }
  };

  /** Build OData filter for unique column with correct quoting */
  const buildFilterForUnique = (internal: string, type: string, raw: any) => {
    const val = coerceValue(type, raw);
    if (val === null || val === undefined || val === "") return null;

    if (type === "Number" || type === "Currency") return `${internal} eq ${val}`;
    if (type === "Boolean") return `${internal} eq ${val ? "true" : "false"}`;
    if (type === "DateTime") return `${internal} eq '${val}'`; // ISO string
    return `${internal} eq '${String(val).replace(/'/g, "''")}'`;
  };

  /** Submit to SP list (type-aware upsert, no doc-lib) */
  const handleSubmit = async () => {
    const listInfo = getSelectedListInfo();
    if (!listInfo) {
      alert("Please select a list.");
      return;
    }
    const uniqueCol = listInfo.columns.find((c) => c.isUniqueId);
    if (!uniqueCol) {
      alert("Unique ID column is not configured in central list.");
      return;
    }

    setIsSubmitting(true);
    setShowSuccessIcon(true);
    setPopupMessage("Updating data... please wait.");
    setSubmitStatus({ success: 0, failed: 0 });

    try {
      for (const row of fileData) {
        try {
          // Build filter for existing item lookup
          const filter = buildFilterForUnique(uniqueCol.internalName!, uniqueCol.type!, row[uniqueCol.name]);
          if (!filter) {
            setSubmitStatus((p) => ({ ...p, failed: p.failed + 1 }));
            continue;
          }

          // Get existing (top 1)
          const items = await sp.web.lists.getById(listInfo.listId).items.filter(filter).top(1).get();

          if (items.length > 0) {
            const existing = items[0];

            // Build update payload (skip undefined to avoid clearing)
            const updatePayload: Record<string, any> = {};
            for (const col of listInfo.columns) {
              const coerced = coerceValue(col.type!, row[col.name]);
              if (coerced !== undefined) updatePayload[col.internalName!] = coerced;
            }

            // Diff and send minimal update
            const updates: Record<string, any> = {};
            let changed = false;
            for (const col of listInfo.columns) {
              const internal = col.internalName!;
              if (updatePayload[internal] === undefined) continue; // don't clear
              const newVal = updatePayload[internal];
              const oldVal = existing[internal];
              const isDiff = newVal !== oldVal && JSON.stringify(newVal) !== JSON.stringify(oldVal);
              if (isDiff) {
                updates[internal] = newVal;
                changed = true;
              }
            }

            if (changed) {
              await sp.web.lists.getById(listInfo.listId).items.getById(existing.Id).update(updates);
            }

            setSubmitStatus((p) => ({ ...p, success: p.success + 1 }));
          } else {
            // Build add payload (undefined -> null to allow empty insert)
            const addPayload: Record<string, any> = {};
            for (const col of listInfo.columns) {
              const coerced = coerceValue(col.type!, row[col.name]);
              addPayload[col.internalName!] = coerced === undefined ? null : coerced;
            }
            await sp.web.lists.getById(listInfo.listId).items.add(addPayload);
            setSubmitStatus((p) => ({ ...p, success: p.success + 1 }));
          }
        } catch (rowErr) {
          console.error("Row failed", {
            uniqueCol: uniqueCol.internalName,
            uniqueVal: row[uniqueCol.name],
            error: rowErr,
          });
          setSubmitStatus((p) => ({ ...p, failed: p.failed + 1 }));
        }
      }

      setPopupMessage("Data updated successfully.");
    } catch (err) {
      console.error(err);
      setPopupMessage("Error occurred while updating.");
      setIsPopupOpen(true);
    } finally {
      setShowSuccessIcon(false);
    }
  };

  const filteredData = fileData.filter((row) =>
    Object.values(row).some((v) => String(v ?? "").toLowerCase().includes(searchTerm.toLowerCase()))
  );

  return (
    <div className={styles.dropdowncontainer}>
      <div className={styles.existTitle}>
        <button>
          <Link to="/selectlisttype">
            <img
              className={styles.defaultimg}
              src={require("../../webparts/excelToSharePointListImporter/assets/BW/back_black.svg")}
            />
            <img
              className={styles.hoverimg}
              src={require("../../webparts/excelToSharePointListImporter/assets/BW/back_white.svg")}
            />
          </Link>
        </button>
        <h1 className={styles.dropdownheader}>Select a List</h1>
      </div>

      <div className={styles.listSelect}>
        <select className={styles.dropdownselect} value={selectedList} onChange={handleDropdownChange}>
          <option value="" hidden>
            -- Select a List --
          </option>
          {lists.map((l) => (
            <option key={l.id} value={l.id}>
              {l.title}
            </option>
          ))}
        </select>
        <button onClick={resetForm}>Reset</button>
      </div>

      {selectedList && (
        <div className={styles.listDetails}>
          <h3>Selected List Details</h3>
          <p>
            <strong>Unique ID Column:</strong> {uniqueIdColumn || "(not configured)"}
          </p>
          <p>
            <strong>Sheet Name:</strong> {sheetName || "(first sheet)"}
          </p>
        </div>
      )}

      {selectedList && (
        <div className={styles.fileuploadcontainer}>
          <h2>Upload File</h2>
          <input type="file" accept=".xlsx, .csv" onChange={handleFileUpload} ref={fileInputRef} />
        </div>
      )}

      {fileData.length > 0 && (
        <>
          <div className={styles.searchBox}>
            <label>Search:</label>
            <input
              type="text"
              placeholder="Type to search..."
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              className={styles.searchInput}
            />
          </div>

          <div className={tabstyles.tableContainer}>
            <table className={tabstyles.dataTable}>
              <thead>
                <tr>
                  {Object.keys(fileData[0]).map((h) => (
                    <th key={h}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filteredData.map((row, i) => (
                  <tr key={i}>
                    {Object.keys(row).map((key) => (
                      <td key={key}>{row[key]}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}

      {isSubmitting && (
        <SuccessPopUp
          showSuccessPopup={isSubmitting}
          showSuccessIcon={showSuccessIcon}
          popupMessage={popupMessage}
          setShowSuccessPopup={setIsSubmitting}
          setShowSuccessIcon={setShowSuccessIcon}
          resetForm={resetForm}
        />
      )}

      {isPopupOpen && <ErrorPopup isOpen={isPopupOpen} message={popupMessage} onClose={() => setIsPopupOpen(false)} />}

      {showPopup && (
        <div className={styles.popup}>
          <div className={styles.popupContent}>{popupMessage}</div>
        </div>
      )}

      {fileData.length > 0 && (
        <div>
          <button className={styles.submitButton} onClick={handleSubmit}>
            Submit
          </button>
          {(submitStatus.success > 0 || submitStatus.failed > 0) && (
            <div className={styles.statusInfo}>
              <p>Update Status:</p>
              <p>Successfully processed: {submitStatus.success}</p>
              <p>Failed rows: {submitStatus.failed}</p>
            </div>
          )}
        </div>
      )}
    </div>
  );
};

export default ExistingList;
