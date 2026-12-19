function checkPayrollBridge() {
  const snapshot=CHI_exchange_({action:'historyRead'});
  const periods=[...new Set(snapshot.rows.map(row=>row[2]).filter(v=>/^\d{4}-\d\d$/.test(v)))].sort();
  const period=periods.at(-2)||periods.at(-1);
  const check=cfJson_('/api/sync/history-preview',{period});
  console.log(JSON.stringify({historyRows:snapshot.rows.length,period,check}));
}
