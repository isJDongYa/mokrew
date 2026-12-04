export const pivotMetadataFixtures = ['xlsx-61-pivot-layout-groups-and-shared-cache.xlsx'];
export const pivotMetadataCases = [
  [137, 'GETPIVOTDATA("Sum of Amount",\'Compact report\'!$B$4)', 750],
  [137, 'GETPIVOTDATA("Sum of Amount",\'Compact report\'!$B$4,"Department","East","Category bundles","Core")', 300],
  [137, 'GETPIVOTDATA("Sum of Amount",\'Outline report\'!$B$4,"Department","East","Shipment months","January")', 300],
  [137, 'GETPIVOTDATA("Total Charges",\'Tabular report\'!$C$4)', 112.5],
  [137, 'GETPIVOTDATA("Total Charges",\'Tabular report\'!$C$4,"Department","East","Amount band","200–299")', 30],
  [137, 'GETPIVOTDATA("Share of Amount",\'Tabular report\'!$C$4,"Department","North","Amount band","300–399")', 0.4],
  [137, 'GETPIVOTDATA("Sum of Amount",\'Outline report\'!$B$4)', 750],
];
