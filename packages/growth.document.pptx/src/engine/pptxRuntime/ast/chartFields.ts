export type ChartField = Readonly<{
  id: string; version: string; name: string; host: string; seriesIndex?: number; axisId?: string;
  pointId?: string; pointIndex?: number; parentId?: string; value?: string; reference?: string;
  pivot?:Readonly<{status:'resolved'|'unresolved';part?:string;cachePart?:string;cacheId?:string;rowCount?:number;columnCount?:number}>;
  flags?: Readonly<Record<string,boolean>>; levels?: readonly (readonly {index:number;value:string}[])[];
}>;
