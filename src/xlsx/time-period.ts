/** Return ExcelJS-compatible conditional-formatting formula (without `=`). */
export function timeFormula(period: string, anchor: string): string {
  switch (period) {
    case 'today':
      return `FLOOR(${anchor},1)=TODAY()`;
    case 'yesterday':
      return `FLOOR(${anchor},1)=TODAY()-1`;
    case 'tomorrow':
      return `FLOOR(${anchor},1)=TODAY()+1`;
    case 'last7Days':
      return `AND(TODAY()-FLOOR(${anchor},1)<=6,FLOOR(${anchor},1)<=TODAY())`;
    case 'thisWeek':
      return `AND(TODAY()-ROUNDDOWN(${anchor},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${anchor},0)-TODAY()<=7-WEEKDAY(TODAY()))`;
    case 'lastWeek':
      return `AND(TODAY()-ROUNDDOWN(${anchor},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${anchor},0)<(WEEKDAY(TODAY())+7))`;
    case 'nextWeek':
      return `AND(ROUNDDOWN(${anchor},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${anchor},0)-TODAY()<(15-WEEKDAY(TODAY())))`;
    case 'thisMonth':
      return `AND(MONTH(${anchor})=MONTH(TODAY()),YEAR(${anchor})=YEAR(TODAY()))`;
    case 'lastMonth':
      return `AND(MONTH(${anchor})=MONTH(EDATE(TODAY(),0-1)),YEAR(${anchor})=YEAR(EDATE(TODAY(),0-1)))`;
    case 'nextMonth':
      return `AND(MONTH(${anchor})=MONTH(EDATE(TODAY(),0+1)),YEAR(${anchor})=YEAR(EDATE(TODAY(),0+1)))`;
    default:
      throw new RangeError(`Invalid time period: ${period}`);
  }
}
