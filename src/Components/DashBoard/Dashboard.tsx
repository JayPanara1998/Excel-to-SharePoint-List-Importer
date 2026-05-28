import * as React from "react";
import { useState, useEffect, useMemo, useCallback } from "react";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
import { sp } from "@pnp/sp";
import "@pnp/sp/lists";
import "@pnp/sp/webs";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import * as XLSX from 'xlsx'; // Import xlsx library
import styles from "../../Components/DashBoard/Dashboard.module.scss"; // Adjust the path as necessary
import { Link } from "react-router-dom";
import { WebPartContext } from "@microsoft/sp-webpart-base";


// Interfaces (remain the same)
interface ISharePointList {
  id: string;
  title: string;
  actualTitle: string;
}

interface IListItem {
  Id: number;
  [key: string]: any;
}

interface IFieldInfo {
  InternalName: string;
  Title: string;
}

interface IInternalColumnFilterDropdownProps {
  columnTitle: string;
  options: string[];
  selectedValues: string[];
  onApply: (selected: string[]) => void;
  onClose: () => void;
}

interface IDashboardProps {
  context: WebPartContext;
  siteUrl: string; // Current site URL
}

// Helper function for filter dropdowns (remains the same)
// CORRECTED Helper function for filter dropdown values
const getFilterableValue = (value: any): string[] => { // Return type is now string[]
  // Handle top-level null, undefined, or single empty string as "(Blank)"
  if (value === null || typeof value === 'undefined') return [""];
  if (value === '') return [""]; // Single empty string field maps to [""] for (Blank)

  if (typeof value === 'object') {
    // Handle single-value complex objects
    if (value.Title) return [String(value.Title)];
    if (value.Label) return [String(value.Label)];
    if (value.Term) return [String(value.Term)];
    if (value.Description && value.Url) return [String(value.Description)]; // For Hyperlinks

    // Handle multi-value complex objects (arrays from SharePoint)
    if (Array.isArray(value)) {
      if (value.length === 0) return [""]; // An empty array is also considered (Blank) for filter options

      const arrValues: string[] = value
        .map(itemInArray => {
          if (itemInArray === null || typeof itemInArray === 'undefined') {
            return null; // These will be filtered out later
          }
          if (typeof itemInArray === 'object') {
            if (itemInArray.Title) return String(itemInArray.Title);
            if (itemInArray.Label) return String(itemInArray.Label);
            if (itemInArray.Term) return String(itemInArray.Term);
            return null; // Unhandled object within array, filter out
          }
          // For primitive values within the array (numbers, booleans, strings)
          // Convert to string. An actual "" (empty string) as a choice in a multi-choice is valid.
          return String(itemInArray);
        })
        .filter((mappedValue): mappedValue is string => mappedValue !== null); // Filter out the nulls

      // If after mapping and filtering, the array is empty (e.g., array of unhandled objects), treat as (Blank)
      return arrValues.length > 0 ? arrValues : [""];
    }
    // If it's an object but not one of the handled types above (and not an array)
    return [""]; // Treat other unhandled complex objects as (Blank)
  }

  // Handle primitive types
  if (typeof value === 'boolean') {
    return [value ? "Yes" : "No"];
  }

  // Check for SharePoint date string format
  if (typeof value === 'string' && /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(Z|([+-]\d{2}:\d{2}))?/.test(value)) {
    return [new Date(value).toLocaleDateString()]; // Format date for filter options
  }

  // For other simple strings, numbers, etc. Convert to string.
  // If the value, after conversion to string, is empty, it was already caught at the top.
  return [String(value)];
};

// Helper: Get a single searchable string from a cell value (for global search)
const getSearchableStringForGlobal = (value: any): string => {
  if (value === null || typeof value === 'undefined') {
    return "";
  }
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
    return String(value).toLowerCase();
  }
  if (typeof value === 'object') {
    if (value.Title) return String(value.Title).toLowerCase();
    if (value.Label) return String(value.Label).toLowerCase();
    if (value.Term) return String(value.Term).toLowerCase();
    if (value.Description && value.Url) return String(value.Description).toLowerCase(); // Search by description for links

    if (Array.isArray(value) && value.length > 0) {
      return value
        .map(v => {
          if (typeof v === 'object') {
            if (v.Title) return String(v.Title).toLowerCase();
            if (v.Label) return String(v.Label).toLowerCase();
            if (v.Term) return String(v.Term).toLowerCase();
            return "";
          }
          return String(v).toLowerCase();
        })
        .join(" ");
    }
    // For other complex objects, maybe JSON.stringify, or ignore by returning ""
    return "";
  }
  return "";
};

// Helper: Get a cell value suitable for Excel export
const getExportableCellValue = (value: any, internalName: string, listColumns: IFieldInfo[]): string | number | boolean | Date | null => {
  if (value === null || typeof value === 'undefined') {
    return null; // Excel will treat this as an empty cell
  }

  // If it's a known date string, convert to JS Date object for better Excel handling
  if (typeof value === 'string' && /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(Z|([+-]\d{2}:\d{2}))?/.test(value)) {
    return new Date(value);
  }

  if (typeof value === 'object') {
    if (value.Title) return value.Title; // Lookup, Person/Group (single)
    if (value.Label) return value.Label; // Managed Metadata (single)
    if (value.Term) return value.Term;
    if (value.Description && value.Url) return `${value.Description} (${value.Url})`; // Hyperlink

    if (Array.isArray(value) && value.length > 0) { // Multi-selects
      return value.map(v => {
        if (typeof v === 'object') {
          if (v.Title) return v.Title;
          if (v.Label) return v.Label;
          if (v.Term) return v.Term;
          return JSON.stringify(v); // fallback for object in array
        }
        return v;
      }).join('; '); // Join multi-values with semicolon for Excel
    }
    return JSON.stringify(value); // Fallback for other objects
  }
  // Return basic types directly
  if (typeof value === 'boolean' || typeof value === 'number') {
    return value;
  }
  return String(value);
};


const getUniqueColumnValues = (items: IListItem[], internalName: string): string[] => {
  const values = new Set<string>();
  items.forEach(item => {
    const itemValues = getFilterableValue(item[internalName]);
    if (itemValues) { // itemValues is now always an array, even if for (Blank) it's ['']
      itemValues.forEach(val => values.add(val));
    }
  });
  return Array.from(values).sort((a, b) => {
    if (a === "") return -1; // (Blank) always first
    if (b === "") return 1;
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
  });
};


const Dashboard: React.FC<IDashboardProps> = ({ context, siteUrl }) => {
  const [availableLists, setAvailableLists] = useState<ISharePointList[]>([]);
  const [selectedListTitle, setSelectedListTitle] = useState<string>("");
  const [listItems, setListItems] = useState<IListItem[]>([]);
  const [listColumns, setListColumns] = useState<IFieldInfo[]>([]);
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  const [activeFilters, setActiveFilters] = useState<{ [key: string]: string[] }>({});
  const [openFilterDropdown, setOpenFilterDropdown] = useState<string | null>(null);
  const [globalSearchTerm, setGlobalSearchTerm] = useState<string>(""); // New state for global search

  // --- NESTED InternalColumnFilterDropdown COMPONENT ---
  const InternalColumnFilterDropdown: React.FC<IInternalColumnFilterDropdownProps> = ({ /* ... same as before ... */
    columnTitle, options, selectedValues, onApply, onClose,
  }) => {
    const [currentSelections, setCurrentSelections] = useState<string[]>(selectedValues);
    const [searchTerm, setSearchTerm] = useState<string>("");

    useEffect(() => { setCurrentSelections(selectedValues); }, [selectedValues]);

    const handleCheckboxChange = (option: string) => {
      setCurrentSelections((prev) =>
        prev.includes(option) ? prev.filter((item) => item !== option) : [...prev, option]
      );
    };
    const filteredOptions = useMemo(() => options.filter(opt =>
      (opt === "" ? "(blank)" : opt).toLowerCase().includes(searchTerm.toLowerCase())
    ).sort((a, b) => { // Ensure (Blank) sorts correctly if search term is empty
      if (a === "" && searchTerm === "") return -1;
      if (b === "" && searchTerm === "") return 1;
      return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
    }),
      [options, searchTerm]
    );
    const handleSelectAll = () => {
      const allVisibleSelected = filteredOptions.length > 0 && filteredOptions.every(opt => currentSelections.includes(opt));
      if (allVisibleSelected) {
        setCurrentSelections(prev => prev.filter(sel => !filteredOptions.includes(sel)));
      } else {
        setCurrentSelections(prev => Array.from(new Set([...prev, ...filteredOptions])));
      }
    };
    const handleClearLocal = () => {
      setCurrentSelections(prev => prev.filter(sel => !filteredOptions.includes(sel)));
    };
    const handleApplyFilter = () => { onApply(currentSelections); onClose(); };




    return (
      <div className={styles.filterDropdown} onClick={(e) => e.stopPropagation()}>
        <div className={styles.dropdownHeader}>Filter by {columnTitle}
          <button onClick={onClose} className={styles.closeButton}>×</button>
        </div>
        <div className={styles.dropdownSearch}>
          <input type="text" className={styles.dropdownSearchInput} placeholder="Search values..." value={searchTerm} onChange={(e) => setSearchTerm(e.target.value)} />
        </div>
        <div className={styles.dropdownActions}>
          <button onClick={handleSelectAll}>
            {filteredOptions.length > 0 && filteredOptions.every(opt => currentSelections.includes(opt)) ? 'Deselect All Visible' : 'Select All Visible'}
          </button>
          <button onClick={handleClearLocal}>Clear Visible Selections</button>
        </div>
        <ul className={styles.optionsList}>
          {filteredOptions.length === 0 && <li>No matching values</li>}
          {filteredOptions.map((option) => (
            <li key={option}><label><input type="checkbox" checked={currentSelections.includes(option)} onChange={() => handleCheckboxChange(option)} />
              {option === "" ? <em>(Blank)</em> : option}</label>
            </li>
          ))}
        </ul>
        <div className={styles.dropdownFooter}>
          <button onClick={handleApplyFilter} className={styles.applyButton}>Apply</button>
          <button onClick={onClose}>Cancel</button>
        </div>
      </div>
    );
  };
  // --- END OF InternalColumnFilterDropdown ---
  /*useEffect(() => {
    const isWorkbench = window.location.href.indexOf("workbench.aspx") !== -1;

    if (!isWorkbench) {
      const navigationType = performance.getEntriesByType('navigation')[0] as PerformanceNavigationTiming;

      if (navigationType && navigationType.type === 'reload') {
        // Redirect to site home page
        window.location.href = context.pageContext.site.absoluteUrl; // Or use a specific URL
      }
    }
  }, []);*/

 /* useEffect(() => { /* ... Get Excel_Importer_Central_List ... same as before 
    setError(null);
    sp.web.lists.getByTitle("Excel_Importer_Central_List").items.select("List_Name", "List_ID").get()
      .then((items) => {
        const sortedItems = items.sort((a, b) => a.List_Name.localeCompare(b.List_Name));
           const uniqueLists: ISharePointList[] = sortedItems.map((item: any, index: number) => ({
          id: `${item.List_Name}-${index}`, title: `${item.List_Name}`, actualTitle: item.List_Name,
        }));
        setAvailableLists(uniqueLists); 
      })
      .catch((err) => { console.error("Error fetching lists from Excel_Importer_Central_List:", err); setError("Failed to load available lists."); setIsLoading(false); });
  }, []);*/


  useEffect(() => {
    
      const listUrl = `${siteUrl}/_api/web/lists/getByTitle('Excel_Importer_Central_List')/items?$select=List_Name, List_ID`;
  
      // Use context.spHttpClient.get to make the call
      context.spHttpClient
        .get(listUrl, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          if (response.ok) {
            return response.json();
          } else {
            throw new Error(`Error fetching lists: ${response.statusText}`);
          }
        })
        .then((data: any) => {
          // Sort and map items
          const sortedItems = data.value.sort((a: any, b: any) => a.List_Name.localeCompare(b.List_Name));
           const uniqueLists: ISharePointList[] = sortedItems.map((item: any, index: number) => ({
          id: `${item.List_Name}-${index}`, title: `${item.List_Name}`, actualTitle: item.List_Name,
        }));
        setAvailableLists(uniqueLists); 
        })
        .catch((error: any) => {
          console.error("Error fetching lists:", error);
        });
    }, []);


  useEffect(() => {
    if (selectedListTitle) {
      setError(null); setListItems([]); setListColumns([]);
      setActiveFilters({}); setOpenFilterDropdown(null); setGlobalSearchTerm(""); // Reset global search

      const fetchListContents = async () => {
        try {
          const allFields = await sp.web.lists.getByTitle(selectedListTitle).fields
            .filter("Hidden eq false and ReadOnlyField eq false and TypeAsString ne 'Computed'")
            .select("InternalName", "Title").get();

          const columnsToExclude = ["Title", "Attachments"]; // Exclude these by default
          const fieldInfos: IFieldInfo[] = allFields
            .filter(f => !columnsToExclude.includes(f.InternalName))
            .map(f => ({ InternalName: f.InternalName, Title: f.Title }));
          setListColumns(fieldInfos);

          const fieldsToSelect = fieldInfos.map(f => f.InternalName);
          if (!fieldsToSelect.includes("Id")) { fieldsToSelect.push("Id"); }

          const items = await sp.web.lists.getByTitle(selectedListTitle).items.select(...fieldsToSelect).getAll();
          setListItems(items as IListItem[]);
        } catch (err) {
          console.error(`Error fetching data for list "${selectedListTitle}":`, err);
          setError(`Failed to load data for list "${selectedListTitle}".`);
        } finally {
          setIsLoading(false);
        }
      };
      void fetchListContents();
    } else {
      setListItems([]); setListColumns([]); setActiveFilters({}); setOpenFilterDropdown(null); setGlobalSearchTerm(""); // Reset global search
    }
  }, [selectedListTitle]);

  const handleDropdownChange = (event: React.ChangeEvent<HTMLSelectElement>) => {
    setSelectedListTitle(event.target.value);
  };

  const handleGlobalSearchChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    setGlobalSearchTerm(event.target.value);
  };

  const resetSelection = () => {
    setSelectedListTitle(""); setError(null); setActiveFilters({});
    setOpenFilterDropdown(null); setGlobalSearchTerm(""); // Reset global search
  };

  const toggleFilterDropdown = (internalName: string) => {
    setOpenFilterDropdown(prev => (prev === internalName ? null : internalName));
  };

  const handleApplyColumnFilter = useCallback((internalName: string, selectedColumnValues: string[]) => {
    setActiveFilters(prev => {
      const newFilters = { ...prev };
      if (selectedColumnValues.length > 0) { newFilters[internalName] = selectedColumnValues; }
      else { delete newFilters[internalName]; }
      return newFilters;
    });
  }, []);

  const getDropdownOptions = useCallback((columnInternalName: string): string[] => {
    let itemsToConsider = listItems;
    Object.keys(activeFilters).forEach(filterKey => {
      if (filterKey === columnInternalName) return;
      const selectedValuesForFilter = activeFilters[filterKey];
      if (selectedValuesForFilter && selectedValuesForFilter.length > 0) {
        itemsToConsider = itemsToConsider.filter(item => {
          const itemCellValues = getFilterableValue(item[filterKey]); // Will be array, e.g. [""] for blank
          return itemCellValues.some(val => selectedValuesForFilter.includes(val));
        });
      }
    });
    return getUniqueColumnValues(itemsToConsider, columnInternalName);
  }, [listItems, activeFilters]);

  // This is the final list of items displayed in the table, after ALL filters
  const finalFilteredItems = useMemo(() => {
    let items = listItems;

    // 1. Apply column filters
    if (Object.keys(activeFilters).length > 0) {
      items = items.filter(item => {
        return Object.keys(activeFilters).every(filterInternalName => {
          const selectedValues = activeFilters[filterInternalName];
          if (!selectedValues || selectedValues.length === 0) return true;
          const itemCellValues = getFilterableValue(item[filterInternalName]); // Array, e.g. [""] for blank
          return itemCellValues.some(cellVal => selectedValues.includes(cellVal));
        });
      });
    }

    // 2. Apply global search term to the result of column filters
    if (globalSearchTerm.trim() !== "") {
      const lowerGlobalSearchTerm = globalSearchTerm.toLowerCase();
      items = items.filter(item => {
        // Search across all *displayed* columns
        return listColumns.some(col => {
          const cellValue = item[col.InternalName];
          const searchableCellValue = getSearchableStringForGlobal(cellValue);
          return searchableCellValue.includes(lowerGlobalSearchTerm);
        });
      });
    }
    return items;
  }, [listItems, activeFilters, globalSearchTerm, listColumns]);


  const renderCellContent = (item: IListItem, internalName: string): React.ReactNode => { /* ... same as before ... */

    const value = item[internalName];
    if (value === null || typeof value === 'undefined') return <em></em>;
    if (typeof value === 'object') {
      if (value.Title) return value.Title;
      if (value.Label) return value.Label;
      if (value.Term) return value.Term;
      if (value.Description && value.Url) return <a href={value.Url} target="_blank" rel="noopener noreferrer">{value.Description}</a>;
      if (Array.isArray(value) && value.length > 0) {
        return value.map((v: any, i: number) => {
          let displayVal;
          if (typeof v === 'object') {
            if (v.Title) displayVal = v.Title;
            else if (v.Label) displayVal = v.Label;
            else if (v.Term) displayVal = v.Term;
            else displayVal = JSON.stringify(v);
          } else { displayVal = v; }
          return <span key={i}>{displayVal}{i < value.length - 1 ? ', ' : ''}</span>;
        });
      }
      return JSON.stringify(value);
    }
    if (typeof value === 'boolean') return value ? "Yes" : "No";
    if (typeof value === 'string' && /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(Z|([+-]\d{2}:\d{2}))?/.test(value)) {
      return new Date(value).toLocaleString();
    }
    return String(value);
  };

  const FilterIcon = ({ active }: { active: boolean }) => ( /* ... same as before ... */
    <svg viewBox="0 0 20 20" width="16" height="16" fill={active ? "#0078d4" : "currentColor"} style={{ marginLeft: '5px', cursor: 'pointer', verticalAlign: 'middle' }}>
      <path d="M18.5,3H1.5C0.948,3,0.5,3.447,0.5,4s0.448,1,1,1h17c0.552,0,1-0.447,1-1S19.052,3,18.5,3z M13.5,9h-7   C5.948,9,5.5,9.447,5.5,10s0.448,1,1,1h7c0.552,0,1-0.447,1-1S14.052,9,13.5,9z M9.5,15h-3C5.948,15,5.5,15.447,5.5,16   s0.448,1,1,1h3c0.552,0,1-0.447,1-1S10.052,15,9.5,15z" />
    </svg>
  );

  const handleExportToExcel = () => {
    if (finalFilteredItems.length === 0) {
      alert("No data to export.");
      return;
    }

    // Prepare data for export: array of objects with Column Titles as keys
    const dataToExport = finalFilteredItems.map(item => {
      const row: { [key: string]: any } = {};
      listColumns.forEach(col => {
        row[col.Title] = getExportableCellValue(item[col.InternalName], col.InternalName, listColumns);
      });
      return row;
    });

    const worksheet = XLSX.utils.json_to_sheet(dataToExport);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Filtered Data");

    // Generate filename
    const dateStr = new Date().toISOString().slice(0, 10);
    const listNameForFile = selectedListTitle.replace(/[^a-zA-Z0-9]/g, '_'); // Sanitize list name
    XLSX.writeFile(workbook, `${listNameForFile}_${dateStr}.xlsx`);
  };

  const resetSelectedFilter = () => {
    setError(null); setActiveFilters({});
    setGlobalSearchTerm(""); // Reset global search
  };


  return (
    <div className={styles.dropdowncontainer}>
      <div className={styles.existTitle}> {/* ... Title bar ... same as before */}
        <button><Link to="/"><img
          className={styles.defaultimg}
          src={require("../../../src/webparts/excelToSharePointListImporter/assets/BW/back_black.svg")}
          alt="Bulk-Upload-back-black Image"
        />
          <img
            className={styles.hoverimg}
            src={require("../../../src/webparts/excelToSharePointListImporter/assets/BW/back_white.svg")}
            alt="Bulk-Upload-back-white Image"
          /></Link></button>
        <h1 className={styles.dropdownheader}>Select a List to View Data</h1>

      </div>

      <select className={styles.dropdownselect} value={selectedListTitle} onChange={handleDropdownChange} disabled={isLoading && availableLists.length === 0}>
        <option value="" hidden={true}>-- Select a List --</option>
        {availableLists.map((list) => (
          <option key={list.id} value={list.actualTitle}>{list.title}</option>
        ))}
      </select>
      <button onClick={resetSelection} title="Clear selection and data filters" className={styles.Resetbtn}>Reset</button>
      {/* --- NEW Global Search and Export Section --- */}
      {selectedListTitle && listItems.length > 0 && (
        <div className={styles.searchAndExportContainer}>
          <input
            type="text"
            placeholder="Search all table data..."
            value={globalSearchTerm}
            onChange={handleGlobalSearchChange}
            className={styles.globalSearchInput}
          />
          <button
            onClick={resetSelectedFilter}
            className={styles.ResetFilterButton}
            disabled={finalFilteredItems.length === 0}
          >
            Reset Filter
          </button>
          <button
            onClick={handleExportToExcel}
            className={styles.exportButton}
            disabled={finalFilteredItems.length === 0}
          >
            Export to Excel
          </button>
        </div>
      )}

      
      {error && <p className={styles.errorMessage}>Error: {error}</p>}

      {selectedListTitle && listColumns.length > 0 && (
        <div className={styles.tablecontainer} style={{ height: openFilterDropdown ? 'calc(100vh - 370px)' : 'auto', transition: 'height 0.3s ease' }}>

          {/* Use finalFilteredItems for table display */}
          {listItems.length > 0 || Object.keys(activeFilters).length > 0 || globalSearchTerm.trim() !== "" ? (
            <table className={styles.datatable}>
              <thead>
                <tr>
                  {listColumns.filter(col => col.InternalName !== 'AttachmentURL').map((col) => (
                    <th key={col.InternalName}>
                      <div className={styles.headerCellContent} onClick={() => toggleFilterDropdown(col.InternalName)}>
                        {col.Title}
                        <FilterIcon active={!!(activeFilters[col.InternalName] && activeFilters[col.InternalName].length > 0)} />
                      </div>
                      {openFilterDropdown === col.InternalName && (
                        <InternalColumnFilterDropdown
                          columnTitle={col.Title} options={getDropdownOptions(col.InternalName)}
                          selectedValues={activeFilters[col.InternalName] || []}
                          onApply={(selected) => handleApplyColumnFilter(col.InternalName, selected)}
                          onClose={() => setOpenFilterDropdown(null)} />
                      )}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {finalFilteredItems.map((item) => (
                  <tr key={item.Id}>
                    {listColumns.filter((col) => col.InternalName !== "AttachmentURL").map((col) => (
                      <td key={`${item.Id}-${col.InternalName}`}>
                        {renderCellContent(item, col.InternalName)}
                      </td>
                    ))}
                  </tr>
                ))}
                {finalFilteredItems.length === 0 && (listItems.length > 0) && ( // Show only if there were items to filter from
                  <tr><td colSpan={listColumns.length} style={{ textAlign: 'center' }}>
                    No items match your current filter criteria.
                  </td></tr>
                )}
              </tbody>
            </table>
          ) : ( // This case is primarily for when listItems itself is empty initially
            <p>This list is currently empty.</p>
          )}
        </div>
      )}
    </div>
  );
};

export default Dashboard;