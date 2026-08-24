import { IActiveFilters,IReportAggregationInput,IReportColumnConfig,IReportGroup,IReportRow,ReportAggregation } from "../Models/IReportBuilder";

export const computeAggregate=(rows:IReportRow[],field:string,type:ReportAggregation):number=>{
    if(type==="Count") return rows.length;
    const nums=rows.map(r=>Number(r[field])).filter(n=>!isNaN(n));
    switch(type){
        case "Sum":return nums.reduce((a,b)=>a+b,0);
        case "Average":return nums.length?nums.reduce((a,b)=>a+b,0)/nums.length:0;
        case "Min":return nums.length?Math.min(...nums):0;
        case "Max":return nums.length?Math.max(...nums):0;
        default:return 0;
    }
};

export const buildAggregatesForRows=(rows:IReportRow[],columns:IReportColumnConfig[]):Record<string,number>=>{
    const aggregates:Record<string,number>={};
    columns.filter(c=>c.Aggregation!=="None").forEach(c=>{
        aggregates[c.FieldInternalName]=computeAggregate(rows,c.FieldInternalName,c.Aggregation);
    });
    return aggregates;
};

export const buildGroups=(rows:IReportRow[],groupByField:string,columns:IReportColumnConfig[]):IReportGroup[]=>{
    if(!groupByField){
        return [{key:"All",rows,aggregates:buildAggregatesForRows(rows,columns)}];
    }
    const map=new Map<string,IReportRow[]>();
    rows.forEach(r=>{
        const key=String(r[groupByField]??"(blank)");
        if(!map.has(key)) map.set(key,[]);
        (map.get(key) as IReportRow[]).push(r);
    });
    return Array.from(map.entries())
        .sort((a,b)=>a[0].localeCompare(b[0]))
        .map(([key,groupRows])=>({
            key,
            rows:groupRows,
            aggregates:buildAggregatesForRows(groupRows,columns)
        }));
};

export const applyFilters=(rows:IReportRow[],activeFilters:IActiveFilters):IReportRow[]=>{
    const fields=Object.keys(activeFilters);
    if(!fields.length) return rows;
    return rows.filter(row=>fields.every(field=>{
        const val=activeFilters[field];
        if(val===undefined||val===null||val==="") return true;
        if(Array.isArray(val)){
            if(val.length===0) return true;
            if(val[0] instanceof Date||val[1] instanceof Date){
                const rowDate=row[field]?new Date(row[field]):null;
                if(!rowDate) return false;
                if(val[0]&&rowDate<val[0]) return false;
                if(val[1]&&rowDate>val[1]) return false;
                return true;
            }
            return val.indexOf(String(row[field]))!==-1;
        }
        return String(row[field]??"").toLowerCase().indexOf(String(val).toLowerCase())!==-1;
    }));
};

export const buildChartData=(input:IReportAggregationInput):{name:string;value:number}[]=>{
    const {groups,chartField}=input;
    return groups.map(g=>({name:g.key,value:g.aggregates[chartField]??g.rows.length}));
};
