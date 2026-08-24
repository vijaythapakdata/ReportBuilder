import * as React from "react";
import { DatePicker,Dropdown,IDropdownOption,SearchBox } from "@fluentui/react";
import { IActiveFilters,IReportFilterConfig } from "../../../Models/IReportBuilder";
import styles from "./ReportBuilder.module.scss";

export interface IReportFilterBarProps{
    filterConfig:IReportFilterConfig[];
    filterOptions:Record<string,string[]>;
    activeFilters:IActiveFilters;
    setFilter:(field:string,value:any)=>void;
    clearFilters:()=>void;
}

const ReportFilterBar:React.FC<IReportFilterBarProps>=({filterConfig,filterOptions,activeFilters,setFilter,clearFilters})=>{

    if(!filterConfig.length) return null;

    return (
        <div className={styles.filterBar}>
            {filterConfig.map(f=>{
                if(f.FilterType==="Choice"||f.FilterType==="Lookup"){
                    const options:IDropdownOption[]=(filterOptions[f.FieldInternalName]??[]).map(v=>({key:v,text:v}));
                    return (
                        <Dropdown
                        key={f.Id}
                        label={f.DisplayAs}
                        placeholder="All"
                        multiSelect
                        options={options}
                        selectedKeys={activeFilters[f.FieldInternalName]??[]}
                        onChange={(e,option)=>{
                            const current:string[]=activeFilters[f.FieldInternalName]??[];
                            if(!option) return;
                            const next=option.selected?[...current,option.key as string]:current.filter(k=>k!==option.key);
                            setFilter(f.FieldInternalName,next);
                        }}
                        className={styles.filterControl}
                        />
                    );
                }
                if(f.FilterType==="DateRange"){
                    const range:[Date?,Date?]=activeFilters[f.FieldInternalName]??[undefined,undefined];
                    return (
                        <div key={f.Id} className={styles.dateRangeControl}>
                            <DatePicker
                            label={`${f.DisplayAs} From`}
                            value={range[0]}
                            onSelectDate={d=>setFilter(f.FieldInternalName,[d||undefined,range[1]])}
                            />
                            <DatePicker
                            label={`${f.DisplayAs} To`}
                            value={range[1]}
                            onSelectDate={d=>setFilter(f.FieldInternalName,[range[0],d||undefined])}
                            />
                        </div>
                    );
                }
                if(f.FilterType==="Number"){
                    return (
                        <SearchBox
                        key={f.Id}
                        placeholder={f.DisplayAs}
                        value={activeFilters[f.FieldInternalName]??""}
                        onChange={(e,v)=>setFilter(f.FieldInternalName,v??"")}
                        className={styles.filterControl}
                        />
                    );
                }
                return (
                    <SearchBox
                    key={f.Id}
                    placeholder={f.DisplayAs}
                    value={activeFilters[f.FieldInternalName]??""}
                    onChange={(e,v)=>setFilter(f.FieldInternalName,v??"")}
                    className={styles.filterControl}
                    />
                );
            })}
            <button className={styles.clearFiltersBtn} onClick={clearFilters}>Clear Filters</button>
        </div>
    );
};

export default ReportFilterBar;
