import * as React from "react";
import { Bar,BarChart,CartesianGrid,Cell,Legend,Line,LineChart,Pie,PieChart,ResponsiveContainer,Tooltip,XAxis,YAxis } from "recharts";
import { IReportColumnConfig,IReportGroup,ReportChartType } from "../../../Models/IReportBuilder";
import { ChartColorPalette } from "../../../CommonMethods/constants/reportConstants";
import { buildChartData } from "../../../CommonMethods/ReportAggregationHelpers";
import styles from "./ReportBuilder.module.scss";

const XAxisAny=XAxis as any;
const YAxisAny=YAxis as any;

export interface IReportChartViewProps{
    chartType:ReportChartType;
    groups:IReportGroup[];
    columnConfig:IReportColumnConfig[];
}

const ReportChartView:React.FC<IReportChartViewProps>=({chartType,groups,columnConfig})=>{

    const aggregatedColumn=React.useMemo(()=>columnConfig.find(c=>c.Aggregation!=="None"),[columnConfig]);

    if(!aggregatedColumn||chartType==="None") return null;

    const data=buildChartData({groups,chartField:aggregatedColumn.FieldInternalName});

    return (
        <div className={styles.chartContainer}>
            <ResponsiveContainer width="100%" height={360}>
                {chartType==="Bar"?(
                    <BarChart data={data}>
                        <CartesianGrid strokeDasharray="3 3"/>
                        <XAxisAny dataKey="name"/>
                        <YAxisAny/>
                        <Tooltip/>
                        <Bar dataKey="value" fill={ChartColorPalette[0]} name={aggregatedColumn.DisplayAs}/>
                    </BarChart>
                ):chartType==="Line"?(
                    <LineChart data={data}>
                        <CartesianGrid strokeDasharray="3 3"/>
                        <XAxisAny dataKey="name"/>
                        <YAxisAny/>
                        <Tooltip/>
                        <Line type="monotone" dataKey="value" stroke={ChartColorPalette[0]} name={aggregatedColumn.DisplayAs}/>
                    </LineChart>
                ):(
                    <PieChart>
                        <Tooltip/>
                        <Legend/>
                        <Pie
                        data={data}
                        dataKey="value"
                        nameKey="name"
                        outerRadius={120}
                        innerRadius={chartType==="Donut"?60:0}
                        label
                        >
                            {data.map((entry,idx)=>(
                                <Cell key={entry.name} fill={ChartColorPalette[idx%ChartColorPalette.length]}/>
                            ))}
                        </Pie>
                    </PieChart>
                )}
            </ResponsiveContainer>
        </div>
    );
};

export default ReportChartView;