import * as ExcelJS from "exceljs";
import * as fileSaver from "file-saver";
import jsPDF from "jspdf";
import { IReportColumnConfig,IReportGroup } from "../Models/IReportBuilder";

export interface IUseReportExport{
    exportToExcel:()=>Promise<void>;
    exportToPdf:()=>void;
}

const useReportExport=(reportName:string,columnConfig:IReportColumnConfig[],groups:IReportGroup[],groupByField:string,grandTotal:Record<string,number>):IUseReportExport=>{

    const visibleColumns=columnConfig.filter(c=>c.IsVisible);

    const exportToExcel=async():Promise<void>=>{
        const workbook=new ExcelJS.Workbook();
        const sheet=workbook.addWorksheet((reportName||"Report").substring(0,30));
        const headerRow=sheet.addRow([...(groupByField?["Group"]:[]),...visibleColumns.map(c=>c.DisplayAs)]);
        headerRow.font={bold:true};

        groups.forEach(g=>{
            g.rows.forEach(row=>{
                sheet.addRow([...(groupByField?[g.key]:[]),...visibleColumns.map(c=>row[c.FieldInternalName]??"")]);
            });
            if(groupByField&&Object.keys(g.aggregates).length){
                const subtotalRow=sheet.addRow([`${g.key} Subtotal`,...visibleColumns.map(c=>g.aggregates[c.FieldInternalName]??"")]);
                subtotalRow.font={italic:true};
            }
        });

        if(Object.keys(grandTotal).length){
            const totalRow=sheet.addRow([...(groupByField?["Grand Total"]:["Grand Total"]),...visibleColumns.map(c=>grandTotal[c.FieldInternalName]??"")]);
            totalRow.font={bold:true};
        }

        sheet.columns.forEach(col=>{col.width=18;});
        const buffer=await workbook.xlsx.writeBuffer();
        fileSaver.saveAs(new Blob([buffer]),`${reportName||"Report"}.xlsx`);
    };

    const exportToPdf=():void=>{
        try{
            const pdf=new jsPDF("l","mm","a4");
            const margin=10;
            let cursorY=margin;
            pdf.setFontSize(14);
            pdf.setFont("helvetica","bold");
            pdf.text(reportName||"Report",margin,cursorY+4);
            pdf.setFont("helvetica","normal");
            cursorY+=12;

            const colCount=visibleColumns.length+(groupByField?1:0);
            const colWidth=Math.max(20,Math.floor((297-margin*2)/Math.max(1,colCount)));
            const rowHeight=8;
            pdf.setFontSize(8);

            const drawHeaderRow=(y:number):void=>{
                let x=margin;
                pdf.setFont("helvetica","bold");
                if(groupByField){
                    pdf.rect(x,y,colWidth,rowHeight);
                    pdf.text("Group",x+1,y+5,{maxWidth:colWidth-2});
                    x+=colWidth;
                }
                visibleColumns.forEach(col=>{
                    pdf.rect(x,y,colWidth,rowHeight);
                    pdf.text(String(col.DisplayAs),x+1,y+5,{maxWidth:colWidth-2});
                    x+=colWidth;
                });
                pdf.setFont("helvetica","normal");
            };

            const drawDataRow=(y:number,label:string,rowValues:Record<string,any>,bold:boolean):void=>{
                let x=margin;
                if(bold) pdf.setFont("helvetica","bold");
                if(groupByField){
                    pdf.rect(x,y,colWidth,rowHeight);
                    pdf.text(String(label),x+1,y+5,{maxWidth:colWidth-2});
                    x+=colWidth;
                }
                visibleColumns.forEach(col=>{
                    pdf.rect(x,y,colWidth,rowHeight);
                    pdf.text(String(rowValues[col.FieldInternalName]??""),x+1,y+5,{maxWidth:colWidth-2});
                    x+=colWidth;
                });
                if(bold) pdf.setFont("helvetica","normal");
            };

            drawHeaderRow(cursorY);
            cursorY+=rowHeight;

            groups.forEach(g=>{
                g.rows.forEach(row=>{
                    if(cursorY+rowHeight>210-margin){
                        pdf.addPage();
                        cursorY=margin;
                        drawHeaderRow(cursorY);
                        cursorY+=rowHeight;
                    }
                    drawDataRow(cursorY,g.key,row,false);
                    cursorY+=rowHeight;
                });
                if(groupByField&&Object.keys(g.aggregates).length){
                    if(cursorY+rowHeight>210-margin){
                        pdf.addPage();
                        cursorY=margin;
                        drawHeaderRow(cursorY);
                        cursorY+=rowHeight;
                    }
                    drawDataRow(cursorY,`${g.key} Subtotal`,g.aggregates,true);
                    cursorY+=rowHeight;
                }
            });

            if(Object.keys(grandTotal).length){
                if(cursorY+rowHeight>210-margin){
                    pdf.addPage();
                    cursorY=margin;
                    drawHeaderRow(cursorY);
                    cursorY+=rowHeight;
                }
                drawDataRow(cursorY,"Grand Total",grandTotal,true);
            }

            pdf.save(`${reportName||"Report"}.pdf`);
        }
        catch(err){
            console.error(err);
        }
    };

    return {exportToExcel,exportToPdf};
};

export default useReportExport;
