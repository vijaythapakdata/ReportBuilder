import { useState,useEffect,useCallback,useMemo } from "react";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import ReportConfigApi from "../Services/ReportConfigApi";
import ReportDataApi from "../Services/ReportDataApi";
import { applyFilters,buildAggregatesForRows,buildGroups } from "../CommonMethods/ReportAggregationHelpers";
import { IActiveFilters,IReportColumnConfig,IReportConfig,IReportFilterConfig,IReportGroup,IReportRow } from "../Models/IReportBuilder";

export interface IUseReportBuilder{
    loading:boolean;
    reports:IReportConfig[];
    selectedReport:IReportConfig|null;
    selectReport:(reportId:number)=>void;
    columnConfig:IReportColumnConfig[];
    filterConfig:IReportFilterConfig[];
    filterOptions:Record<string,string[]>;
    activeFilters:IActiveFilters;
    setFilter:(field:string,value:any)=>void;
    clearFilters:()=>void;
    groupByField:string;
    setGroupByField:(field:string)=>void;
    filteredRows:IReportRow[];
    groups:IReportGroup[];
    grandTotal:Record<string,number>;
    refresh:()=>void;
}

const useReportBuilder=(context:WebPartContext):IUseReportBuilder=>{
    const siteurl=context.pageContext.web.absoluteUrl;
    const [loading,setLoading]=useState<boolean>(false);
    const [reports,setReports]=useState<IReportConfig[]>([]);
    const [selectedReport,setSelectedReport]=useState<IReportConfig|null>(null);
    const [columnConfig,setColumnConfig]=useState<IReportColumnConfig[]>([]);
    const [filterConfig,setFilterConfig]=useState<IReportFilterConfig[]>([]);
    const [filterOptions,setFilterOptions]=useState<Record<string,string[]>>({});
    const [activeFilters,setActiveFilters]=useState<IActiveFilters>({});
    const [groupByField,setGroupByFieldState]=useState<string>("");
    const [rows,setRows]=useState<IReportRow[]>([]);

    const selectReportInternal=useCallback((report:IReportConfig)=>{
        setSelectedReport(report);
        setGroupByFieldState(report.GroupByField||"");
        setActiveFilters({});
    },[]);

    useEffect(()=>{
        ReportConfigApi.getActiveReports(siteurl).then(list=>{
            setReports(list);
            if(list.length) selectReportInternal(list[0]);
        }).catch(err=>console.error("load reports",err));
    //eslint-disable-next-line react-hooks/exhaustive-deps
    },[siteurl]);

    const selectReport=useCallback((reportId:number)=>{
        const report=reports.find(r=>r.Id===reportId);
        if(report) selectReportInternal(report);
    },[reports,selectReportInternal]);

    const loadReportDetail=useCallback(async()=>{
        if(!selectedReport) return;
        setLoading(true);
        try{
            const [cols,filters]=await Promise.all([
                ReportConfigApi.getColumnConfig(siteurl,selectedReport.Id),
                ReportConfigApi.getFilterConfig(siteurl,selectedReport.Id)
            ]);
            setColumnConfig(cols);
            setFilterConfig(filters);
            const [data,options]=await Promise.all([
                ReportDataApi.getReportData(siteurl,selectedReport.SourceListName,cols),
                ReportConfigApi.getFilterOptions(siteurl,filters,selectedReport.SourceListName)
            ]);
            setRows(data);
            setFilterOptions(options);
        }
        finally{
            setLoading(false);
        }
    },[siteurl,selectedReport]);

    useEffect(()=>{
        loadReportDetail().catch(err=>console.error("loadReportDetail",err));
    },[loadReportDetail]);

    const setFilter=useCallback((field:string,value:any)=>{
        setActiveFilters(prev=>({...prev,[field]:value}));
    },[]);

    const clearFilters=useCallback(()=>{
        setActiveFilters({});
    },[]);

    const setGroupByField=useCallback((field:string)=>{
        setGroupByFieldState(field);
    },[]);

    const filteredRows=useMemo(()=>applyFilters(rows,activeFilters),[rows,activeFilters]);
    const groups=useMemo(()=>buildGroups(filteredRows,groupByField,columnConfig),[filteredRows,groupByField,columnConfig]);
    const grandTotal=useMemo(()=>buildAggregatesForRows(filteredRows,columnConfig),[filteredRows,columnConfig]);

    const refresh=useCallback(()=>{
        loadReportDetail().catch(err=>console.error("refresh",err));
    },[loadReportDetail]);

    return {
        loading,reports,selectedReport,selectReport,columnConfig,filterConfig,filterOptions,
        activeFilters,setFilter,clearFilters,groupByField,setGroupByField,
        filteredRows,groups,grandTotal,refresh
    };
};

export default useReportBuilder;
