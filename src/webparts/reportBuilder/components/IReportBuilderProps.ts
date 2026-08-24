import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IReportBuilderProps{
    description:string;
    isDarkTheme:boolean;
    context:WebPartContext;
}
