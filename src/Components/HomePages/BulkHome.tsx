import * as React from "react";
import { Link } from "react-router-dom";
import styless from "../../Components/HomePages/BulkHome.module.scss";
const Home: React.FC = () => {
  return (
    <div className={`${styless.MainBox}`}>
    <div className={`${styless.HiddenMeta}`}>H</div>
    <div className={`${styless.HeadingBox}`}>
      <div className={`${styless.BulkOperations}`}>
        <h1>Excel to SharePoint List Importer</h1>
      </div>
      <div className={`${styless.BulkOpDetail}`}>
        <div className={`${styless.Information}`}>
        <p>
        Easily transform your Excel data into SharePoint lists — automatically.
        </p>
        </div>
      </div>
    </div>
  
    <div className={`${styless.CardBox}`}>
    <Link to="/selectlisttype">
      <div className={`${styless.BulkUpload}`}>
        <div className={`${styless.BulkUploadInfo}`} >
        <h1>Import Data</h1>
        <p>
          Dive in to rapidly create new SharePoint lists directly from your Excel files.
          Click here to start uploading!
        </p>
      </div>
      <div className={`${styless.BulkUploadIcon}`}>
        <img className={`${styless.defaultIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/plus_black.svg')} alt="Pattern" />
        <img className={`${styless.hoverIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/plus_white.svg')} alt="Pattern" />
      </div>
      </div></Link>
      <Link to="/dashboard">
      <div className={`${styless.Dashboard}`}>
        <div className={`${styless.DashboardInfo}`}>
        <h1>Dashboard</h1>
        <p>
          Get a clear, visual overview of all your SharePoint lists,
          track their status, and gain insights to manage your content efficiently.
        </p>
        </div>
        <div className={`${styless.DashboardIcon}`}>
          <img className={`${styless.defaultIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/dashboard-white.svg')} alt="Pattern" />
          <img className={`${styless.hoverIcon}`} src={require('../../webparts/excelToSharePointListImporter/assets/BW/dashboard-black.svg')} alt="Pattern" />
        </div>
      </div></Link>
    </div>
  </div>
  
  );
};

export default Home;
