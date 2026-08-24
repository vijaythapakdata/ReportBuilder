import {Web} from "@pnp/sp/presets/all";
import { IReportColumnConfig,IReportRow } from "../Models/IReportBuilder";

export default class ReportDataApi{

    private static buildSelectAndExpand(columns:IReportColumnConfig[]):{select:string[];expand:string[]}{
        const select:string[]=["Id","Title"];
        const expand:string[]=[];
        columns.forEach(col=>{
            if((col.DataType==="Lookup"||col.DataType==="Person")&&col.LookupField){
                select.push(`${col.FieldInternalName}/${col.LookupField}`);
                select.push(`${col.FieldInternalName}/Id`);
                if(expand.indexOf(col.FieldInternalName)===-1) expand.push(col.FieldInternalName);
            }
            else if(select.indexOf(col.FieldInternalName)===-1){
                select.push(col.FieldInternalName);
            }
        });
        return {select,expand};
    }

    public static async getReportData(siteurl:string,sourceListName:string,columns:IReportColumnConfig[]):Promise<IReportRow[]>{
        try{
            const web=Web(siteurl);
            const {select,expand}=this.buildSelectAndExpand(columns);
            const allItems:any[]=[];
            let paged=await web.lists
                .getByTitle(sourceListName)
                .items.select(...select)
                .expand(...expand)
                .top(4999)
                .getPaged();
            allItems.push(...paged.results);
            while(paged.hasNext){
                paged=await paged.getNext();
                allItems.push(...paged.results);
            }
            return allItems.map((raw:any)=>this.mapRawToRow(raw,columns));
        }
        catch(err){
            console.error("getReportData",err);
            return [];
        }
    }

    private static mapRawToRow(raw:any,columns:IReportColumnConfig[]):IReportRow{
        const row:IReportRow={Id:raw.Id};
        columns.forEach(col=>{
            if((col.DataType==="Lookup"||col.DataType==="Person")&&col.LookupField){
                row[col.FieldInternalName]=raw[col.FieldInternalName]?raw[col.FieldInternalName][col.LookupField]:"";
            }
            else{
                row[col.FieldInternalName]=raw[col.FieldInternalName];
            }
        });
        return row;
    }
}
