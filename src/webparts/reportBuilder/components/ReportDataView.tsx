import * as React from "react";
import { IReportColumnConfig,IReportGroup } from "../../../Models/IReportBuilder";
import styles from "./ReportBuilder.module.scss";

export interface IReportDataViewProps{
    columnConfig:IReportColumnConfig[];
    groups:IReportGroup[];
    groupByField:string;
    grandTotal:Record<string,number>;
    loading:boolean;
}

const ReportDataView:React.FC<IReportDataViewProps>=({columnConfig,groups,groupByField,grandTotal,loading})=>{

    const visibleColumns=React.useMemo(()=>columnConfig.filter(c=>c.IsVisible),[columnConfig]);

    if(loading){
        return <div className={styles.emptyState}>Loading report...</div>;
    }

    if(!groups.length||groups.every(g=>g.rows.length===0)){
        return <div className={styles.emptyState}>No records to display</div>;
    }

    return (
        <div className={styles.tableWrapper}>
            <table className={styles.reportTable}>
                <thead>
                    <tr>
                        {groupByField&&<th>Group</th>}
                        {visibleColumns.map(c=>(
                            <th key={c.Id} style={{width:c.ColumnWidth}}>{c.DisplayAs}</th>
                        ))}
                    </tr>
                </thead>
                <tbody>
                    {groups.map(g=>(
                        <React.Fragment key={g.key}>
                            {g.rows.map(row=>(
                                <tr key={row.Id}>
                                    {groupByField&&<td className={styles.groupCell}>{g.key}</td>}
                                    {visibleColumns.map(c=>(
                                        <td key={c.Id}>{String(row[c.FieldInternalName]??"")}</td>
                                    ))}
                                </tr>
                            ))}
                            {groupByField&&Object.keys(g.aggregates).length>0&&(
                                <tr className={styles.subtotalRow}>
                                    <td>{g.key} Subtotal</td>
                                    {visibleColumns.map(c=>(
                                        <td key={c.Id}>{g.aggregates[c.FieldInternalName]??""}</td>
                                    ))}
                                </tr>
                            )}
                        </React.Fragment>
                    ))}
                </tbody>
                {Object.keys(grandTotal).length>0&&(
                    <tfoot>
                        <tr className={styles.grandTotalRow}>
                            {groupByField&&<td>Grand Total</td>}
                            {visibleColumns.map(c=>(
                                <td key={c.Id}>{groupByField?(grandTotal[c.FieldInternalName]??""):(c.Aggregation!=="None"?`Total: ${grandTotal[c.FieldInternalName]}`:"")}</td>
                            ))}
                        </tr>
                    </tfoot>
                )}
            </table>
        </div>
    );
};

export default ReportDataView;
