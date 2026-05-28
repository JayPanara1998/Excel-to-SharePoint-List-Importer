import * as React from "react";
import styles from "../../Components/HomePages/ListHome.module.scss";
import { Link } from "react-router-dom";

const SelectList: React.FC = () => {
  return (
    <div className={`${styles.listTypeMainBox}`}>

    <div className={`${styles.listTypeHeadingBox}`}>
      <div className={`${styles.listTypeTitle}`}>
        <h1>Select List</h1>
        <button>
        <Link to="/"><img
            className={styles.defaultimg}
              src={require("../../webparts/excelToSharePointListImporter/assets/BW/back_black.svg")}
              alt="Bulk-Upload-back-black Image"
            />
             <img
             className={styles.hoverimg}
              src={require("../../webparts/excelToSharePointListImporter/assets/BW/back_white.svg")}
              alt="Bulk-Upload-back-white Image"
            /></Link>
            </button>
      </div>
      <div className={`${styles.listTypeDescription}`}>
        <div className={`${styles.listTypeText}`}>
          <p>
            Choose whether you want to create a brand-new SharePoint list or
            update an existing one using your Excel file. Select the option
            below to proceed.
          </p>
        </div>
      </div>
    </div>

    <div className={`${styles.listTypeCardBox}`}>
      <Link to="/newlist">
        <div className={`${styles.listTypeCardNew}`}>
          <div className={`${styles.NewListInfo}`}>
          <h1>New List</h1>
          <p>
            Generate a fresh SharePoint list by uploading an Excel file.
            Define columns and types as needed.
          </p>
          </div>
          <div className={`${styles.NewListIcon}`}>
          <img className={`${styles.defaultIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/list_add_white.svg')} alt="Pattern" />
        <img className={`${styles.hoverIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/list_add_black.svg')} alt="Pattern" />
          </div>
        </div>
      </Link>
      <Link to="/existlist">
        <div className={`${styles.listTypeCardExisting}`}>
        <div className={`${styles.ExistListInfo}`}>
          <h1>Existing List</h1>
          <p>
            Update an existing SharePoint list with new data using your Excel sheet.
            Keep your content current and organized.
          </p>
          </div>
        <div className={`${styles.ExistListIcon}`}>
        <img className={`${styles.defaultIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/list_update_white.svg')} alt="Pattern" />
        <img className={`${styles.hoverIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/list_update_black.svg')} alt="Pattern" />
        </div>
        </div>
      </Link>
    </div>
  </div>
  );
};

export default SelectList;
