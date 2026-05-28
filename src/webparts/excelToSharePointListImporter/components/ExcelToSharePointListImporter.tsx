import * as React from "react";
import { HashRouter as Router, Routes, Route } from 'react-router-dom';
// import styles from './ExcelToSharePointListImporter.module.scss';
import type { IExcelToSharePointListImporterProps } from "./IExcelToSharePointListImporterProps";
import HOME from "../../../Components/HomePages/BulkHome";
import ListHome from "../../../Components/HomePages/ListHome";
import NewList from "../../../Components/BulkUpload/NewList";
import ExistingList from "../../../Components/BulkUpload/ExistingList";
import Dashboard from "../../../Components/DashBoard/Dashboard";
export default class ExcelToSharePointListImporter extends React.Component<IExcelToSharePointListImporterProps> {
  public render(): React.ReactElement<IExcelToSharePointListImporterProps> {
    const { context , siteUrl} = this.props;

    return (
      <Router>
        <Routes>
          <Route path="/" element={<HOME/>} />
          <Route path='/selectlisttype' element={<ListHome/>}></Route>
          <Route path='/newlist' element={<NewList context={context} />}></Route>
          <Route path='/existlist' element={<ExistingList siteUrl={siteUrl} context={context} />}></Route>
          <Route path='/dashboard' element={<Dashboard context={context} siteUrl={siteUrl} />}></Route>
        </Routes>
      </Router>
    )
  }
}
