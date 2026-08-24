import {Web} from "@pnp/sp/presets/all";
import "@pnp/sp/fields";
import { ReportListConstants,ReportQueryConstants } from "../CommonMethods/constants/reportConstants";
import { IReportColumnConfig,IReportConfig,IReportFilterConfig } from "../Models/IReportBuilder";

export default class ReportConfigApi{

    public static async getActiveReports(siteurl:string):Promise<IReportConfig[]>{
        try{
            const web=Web(siteurl);
            const items:any[]=await web.lists
                .getByTitle(ReportListConstants.ReportConfigurationsList)
                .items.select(ReportQueryConstants.ReportConfig.SelectAll)
                .filter("IsActive eq 1")
                .orderBy("OrderBy",true)
                .top(4999)
                .get();
            return items.map(this.mapReportConfig);
        }
        catch(err){
            console.error("getActiveReports",err);
            return [];
        }
    }

    private static mapReportConfig(raw:any):IReportConfig{
        return {
            Id:raw.Id,
            Title:raw.Title,
            SourceListName:raw.SourceListName,
            GroupByField:raw.GroupByField||undefined,
            ChartType:raw.ChartType||"None",
            Description:raw.Description||"",
            IsActive:!!raw.IsActive,
            OrderBy:raw.OrderBy,
            EnableExportExcel:raw.EnableExportExcel!==false,
            EnableExportPdf:raw.EnableExportPdf!==false
        };
    }

    public static async getColumnConfig(siteurl:string,reportId:number):Promise<IReportColumnConfig[]>{
        try{
            const web=Web(siteurl);
            const items:any[]=await web.lists
                .getByTitle(ReportListConstants.ReportColumnConfigurationsList)
                .items.select(ReportQueryConstants.ReportColumnConfig.SelectAll,"ReportId/Id")
                .expand("ReportId")
                .orderBy("OrderBy",true)
                .top(4999)
                .get();
            const matched=items.filter(i=>i.ReportId&&i.ReportId.Id===reportId);
            return matched.map(this.mapColumnConfig);
        }
        catch(err){
            console.error("getColumnConfig",err);
            return [];
        }
    }

    private static mapColumnConfig(raw:any):IReportColumnConfig{
        return {
            Id:raw.Id,
            FieldInternalName:raw.FieldInternalName,
            DisplayAs:raw.DisplayAs||raw.FieldInternalName,
            DataType:raw.DataType||"Text",
            Aggregation:raw.Aggregation||"None",
            IsVisible:raw.IsVisible!==false,
            IsGroupable:!!raw.IsGroupable,
            IsFilterable:!!raw.IsFilterable,
            IsSortable:raw.IsSortable!==false,
            LookupListName:raw.LookupListName||undefined,
            LookupField:raw.LookupField||"Title",
            ColumnWidth:raw.ColumnWidth||150,
            OrderBy:raw.OrderBy
        };
    }

    public static async getFilterConfig(siteurl:string,reportId:number):Promise<IReportFilterConfig[]>{
        try{
            const web=Web(siteurl);
            const items:any[]=await web.lists
                .getByTitle(ReportListConstants.ReportFilterConfigurationsList)
                .items.select(ReportQueryConstants.ReportFilterConfig.SelectAll,"ReportId/Id")
                .expand("ReportId")
                .orderBy("OrderBy",true)
                .top(4999)
                .get();
            const matched=items.filter(i=>i.ReportId&&i.ReportId.Id===reportId);
            return matched.map(this.mapFilterConfig);
        }
        catch(err){
            console.error("getFilterConfig",err);
            return [];
        }
    }

    private static mapFilterConfig(raw:any):IReportFilterConfig{
        return {
            Id:raw.Id,
            FieldInternalName:raw.FieldInternalName,
            DisplayAs:raw.DisplayAs||raw.FieldInternalName,
            FilterType:raw.FilterType||"Text",
            LookupListName:raw.LookupListName||undefined,
            LookupField:raw.LookupField||"Title",
            DefaultValue:raw.DefaultValue||"",
            OrderBy:raw.OrderBy
        };
    }

    public static async getFilterOptions(siteurl:string,filters:IReportFilterConfig[],sourceListName:string):Promise<Record<string,string[]>>{
        const web=Web(siteurl);
        const map:Record<string,string[]>={};
        await Promise.all(filters.filter(f=>f.FilterType==="Choice"||f.FilterType==="Lookup").map(async f=>{
            try{
                if(f.FilterType==="Choice"){
                    const field:any=await web.lists
                        .getByTitle(sourceListName)
                        .fields.getByInternalNameOrTitle(f.FieldInternalName)
                        .get();
                    map[f.FieldInternalName]=(field?.Choices??[]) as string[];
                }
                else if(f.FilterType==="Lookup"&&f.LookupListName){
                    const lookupField=f.LookupField||"Title";
                    const items:any[]=await web.lists
                        .getByTitle(f.LookupListName)
                        .items.select(lookupField)
                        .top(4999)
                        .get();
                    const values=items.map(i=>i[lookupField]).filter(v=>v!==null&&v!==undefined&&v!=="");
                    map[f.FieldInternalName]=Array.from(new Set(values.map(String))).sort();
                }
            }
            catch(err){
                console.error(`getFilterOptions:${f.FieldInternalName}`,err);
                map[f.FieldInternalName]=[];
            }
        }));
        return map;
    }
}