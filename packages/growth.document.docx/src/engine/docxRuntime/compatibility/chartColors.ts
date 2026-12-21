type Plot = {
  type:string;
  varyColors?:boolean;
  series:readonly unknown[];
  filteredSeries?:readonly unknown[];
};

// An explicit varyColors switch is applied to a single unambiguous series.
// In combination charts and filtered groups keep the series palette.
export function varyChartPoints(plots:readonly Plot[]) {
  const [plot] = plots;
  return plots.length===1 && !!plot && plot.series.length===1 && !plot.filteredSeries?.length
    && plot.varyColors===true && ['bar','line','pie'].includes(plot.type);
}
