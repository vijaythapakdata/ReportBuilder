export type ReportChartType="None"|"Bar"|"Line"|"Pie"|"Donut";
export type ReportAggregation="None"|"Sum"|"Average"|"Count"|"Min"|"Max";
export type ReportColumnDataType="Text"|"Number"|"Currency"|"Date"|"Choice"|"Lookup"|"Person"|"Boolean";
export type ReportFilterType="Text"|"Choice"|"Lookup"|"DateRange"|"Number"|"Boolean";
export type ReportViewMode="Table"|"Chart";

export interface IReportConfig{
    Id:number;
    Title:string;
    SourceListName:string;
    GroupByField?:string;
    ChartType:ReportChartType;
    Description?:string;
    IsActive:boolean;
    OrderBy?:number;
    EnableExportExcel:boolean;
    EnableExportPdf:boolean;
}

export interface IReportColumnConfig{
    Id:number;
    FieldInternalName:string;
    DisplayAs:string;
    DataType:ReportColumnDataType;
    Aggregation:ReportAggregation;
    IsVisible:boolean;
    IsGroupable:boolean;
    IsFilterable:boolean;
    IsSortable:boolean;
    LookupListName?:string;
    LookupField?:string;
    ColumnWidth?:number;
    OrderBy?:number;
}

export interface IReportFilterConfig{
    Id:number;
    FieldInternalName:string;
    DisplayAs:string;
    FilterType:ReportFilterType;
    LookupListName?:string;
    LookupField?:string;
    DefaultValue?:string;
    OrderBy?:number;
}

export interface IReportRow{
    Id:number;
    [fieldName:string]:any;
}

export interface IReportGroup{
    key:string;
    rows:IReportRow[];
    aggregates:Record<string,number>;
}

export interface IActiveFilters{
    [fieldInternalName:string]:any;
}

export interface IReportAggregationInput{
    groups:IReportGroup[];
    chartField:string;
}
