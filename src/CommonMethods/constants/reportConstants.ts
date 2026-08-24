export const ReportListConstants={
    ReportConfigurationsList:"Report Configurations",
    ReportColumnConfigurationsList:"Report Column Configurations",
    ReportFilterConfigurationsList:"Report Filter Configurations"
};

export const ReportQueryConstants={
    ReportConfig:{
        SelectAll:"Id,Title,SourceListName,GroupByField,ChartType,Description,IsActive,OrderBy,EnableExportExcel,EnableExportPdf"
    },
    ReportColumnConfig:{
        SelectAll:"Id,Title,FieldInternalName,DisplayAs,DataType,Aggregation,IsVisible,IsGroupable,IsFilterable,IsSortable,LookupListName,LookupField,ColumnWidth,OrderBy"
    },
    ReportFilterConfig:{
        SelectAll:"Id,Title,FieldInternalName,DisplayAs,FilterType,LookupListName,LookupField,DefaultValue,OrderBy"
    }
};

export const ChartColorPalette=["#0078D4","#107C10","#D83B01","#5C2D91","#008272","#B4009E","#FFB900","#E81123"];