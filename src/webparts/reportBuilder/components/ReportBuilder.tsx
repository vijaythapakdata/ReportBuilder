import * as React from "react";
import { Dropdown,IDropdownOption,Spinner,SpinnerSize } from "@fluentui/react";
import { IReportBuilderProps } from "./IReportBuilderProps";
import useReportBuilder from "../../../hooks/useReportBuilder";
import useReportExport from "../../../hooks/useReportExport";
import ReportFilterBar from "./ReportFilterBar";
import ReportChartView from "./ReportChartView";
import ReportDataView from "./ReportDataView";
import { ReportViewMode } from "../../../Models/IReportBuilder";
import styles from "./ReportBuilder.module.scss";

const ReportBuilder:React.FC<IReportBuilderProps>=(props)=>{

    const {
        loading,reports,selectedReport,selectReport,columnConfig,filterConfig,filterOptions,
        activeFilters,setFilter,clearFilters,groupByField,setGroupByField,
        groups,grandTotal,refresh
    }=useReportBuilder(props.context);

    const {exportToExcel,exportToPdf}=useReportExport(
        selectedReport?.Title||"Report",
        columnConfig,
        groups,
        groupByField,
        grandTotal
    );

    const [viewMode,setViewMode]=React.useState<ReportViewMode>("Table");

    const reportOptions:IDropdownOption[]=reports.map(r=>({key:r.Id,text:r.Title}));
    const groupableColumns=columnConfig.filter(c=>c.IsGroupable);
    const groupByOptions:IDropdownOption[]=[
        {key:"",text:"No Grouping"},
        ...groupableColumns.map(c=>({key:c.FieldInternalName,text:c.DisplayAs}))
    ];

    return (
        <div className={styles.reportBuilder}>
            <div className={styles.headerRow}>
                <div className={styles.headerLeft}>
                    <p className={styles.reportTitle}>{selectedReport?.Title||"Report Builder"}</p>
                    {selectedReport?.Description&&<p className={styles.reportDescription}>{selectedReport.Description}</p>}
                </div>
                <Dropdown
                className={styles.reportSelector}
                label="Report"
                options={reportOptions}
                selectedKey={selectedReport?.Id}
                onChange={(e,option)=>option&&selectReport(option.key as number)}
                />
            </div>

            <ReportFilterBar
            filterConfig={filterConfig}
            filterOptions={filterOptions}
            activeFilters={activeFilters}
            setFilter={setFilter}
            clearFilters={clearFilters}
            />

            <div className={styles.toolbar}>
                {groupableColumns.length>0&&(
                    <div className={styles.groupByRow}>
                        <Dropdown
                        label="Group By"
                        options={groupByOptions}
                        selectedKey={groupByField}
                        onChange={(e,option)=>option&&setGroupByField(option.key as string)}
                        styles={{root:{minWidth:200}}}
                        />
                    </div>
                )}

                <div className={styles.toolbarSpacer}/>

                {selectedReport&&selectedReport.ChartType!=="None"&&(
                    <div className={styles.viewToggle}>
                        <button
                        className={`${styles.viewToggleBtn} ${viewMode==="Table"?styles.active:""}`}
                        onClick={()=>setViewMode("Table")}
                        >Table</button>
                        <button
                        className={`${styles.viewToggleBtn} ${viewMode==="Chart"?styles.active:""}`}
                        onClick={()=>setViewMode("Chart")}
                        >Chart</button>
                    </div>
                )}

                <button className={styles.iconButton} onClick={refresh}>Refresh</button>
                {selectedReport?.EnableExportExcel&&(
                    <button className={styles.iconButton} onClick={()=>{exportToExcel().catch(err=>console.error(err));}}>Export Excel</button>
                )}
                {selectedReport?.EnableExportPdf&&(
                    <button className={styles.iconButton} onClick={exportToPdf}>Export PDF</button>
                )}
            </div>

            {loading&&(
                <div className={styles.emptyState}>
                    <Spinner size={SpinnerSize.medium} label="Loading report..."/>
                </div>
            )}

            {!loading&&viewMode==="Chart"&&selectedReport&&(
                <ReportChartView
                chartType={selectedReport.ChartType}
                groups={groups}
                columnConfig={columnConfig}
                />
            )}

            {!loading&&viewMode==="Table"&&(
                <ReportDataView
                columnConfig={columnConfig}
                groups={groups}
                groupByField={groupByField}
                grandTotal={grandTotal}
                loading={false}
                />
            )}
        </div>
    );
};

export default ReportBuilder;
