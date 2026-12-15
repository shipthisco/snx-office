import { describe, expect, it } from 'vitest';
import { TestWorkbook } from '../test-host';
import './index';

const w = new TestWorkbook();
w.set({
  A1: '=DATE(2012,11,22)',
  A2: '=DATE(2012,12,4)',
  A3: '=DATE(2013,1,21)',
});
w.engine.rebuild();
const c = (f: string) => w.calc(f);
const near = (f: string, v: number, digits = 6) => expect(c(f) as number).toBeCloseTo(v, digits);

describe('date construction and parts', () => {
  it('DATE / TIME', () => {
    expect(c('DATE(2024,1,1)')).toBe(45292);
    expect(c('DATE(2008,14,2)')).toBe(c('DATE(2009,2,2)'));
    expect(c('DATE(2024,3,0)')).toBe(c('DATE(2024,2,29)'));
    expect(c('DATE(1900,2,29)')).toBe(60);
    expect(c('DATE(108,1,2)')).toBe(c('DATE(2008,1,2)'));
    expect(c('DATE(10000,1,1)')).toBe('#NUM!');
    expect(c('TIME(12,0,0)')).toBe(0.5);
    expect(c('TIME(27,0,0)')).toBe(0.125);
    near('TIME(0,90,30)', (90 * 60 + 30) / 86400, 12);
    expect(c('TIME(-1,0,0)')).toBe('#NUM!');
  });
  it('YEAR / MONTH / DAY / HOUR / MINUTE / SECOND', () => {
    expect(c('YEAR(45292)')).toBe(2024);
    expect(c('MONTH(DATE(2024,7,15))')).toBe(7);
    expect(c('DAY(DATE(2024,7,15))')).toBe(15);
    expect(c('YEAR("2024-03-05")')).toBe(2024);
    expect(c('DAY(60)')).toBe(29);
    expect(c('HOUR(0.75)')).toBe(18);
    expect(c('MINUTE("12:45:00 PM")')).toBe(45);
    expect(c('SECOND("4:48:18 PM")')).toBe(18);
    expect(c('SECOND(0.5+0.6/86400)')).toBe(1);
    expect(c('YEAR(-1)')).toBe('#NUM!');
    expect(c('YEAR("abc")')).toBe('#VALUE!');
  });
  it('WEEKDAY / WEEKNUM / ISOWEEKNUM', () => {
    expect(c('WEEKDAY(DATE(2024,1,1))')).toBe(2);
    expect(c('WEEKDAY(DATE(2024,1,1),2)')).toBe(1);
    expect(c('WEEKDAY(DATE(2024,1,1),3)')).toBe(0);
    expect(c('WEEKDAY(DATE(2024,1,7),2)')).toBe(7);
    expect(c('WEEKDAY(DATE(2024,1,2),12)')).toBe(1);
    expect(c('WEEKDAY(DATE(2024,1,7),17)')).toBe(1);
    expect(c('WEEKDAY(DATE(2024,1,1),9)')).toBe('#NUM!');
    expect(c('WEEKNUM(DATE(2012,3,9))')).toBe(10);
    expect(c('WEEKNUM(DATE(2012,3,9),2)')).toBe(11);
    expect(c('WEEKNUM(DATE(2021,1,1),21)')).toBe(53);
    expect(c('ISOWEEKNUM(DATE(2012,3,9))')).toBe(10);
    expect(c('ISOWEEKNUM(DATE(2021,1,1))')).toBe(53);
    expect(c('ISOWEEKNUM(DATE(2024,12,30))')).toBe(1);
  });
});

describe('date arithmetic', () => {
  it('EDATE / EOMONTH', () => {
    expect(c('EDATE(DATE(2011,1,31),1)')).toBe(c('DATE(2011,2,28)'));
    expect(c('EDATE(DATE(2011,1,15),-1)')).toBe(c('DATE(2010,12,15)'));
    expect(c('EOMONTH(DATE(2011,1,1),1)')).toBe(40602);
    expect(c('EOMONTH(DATE(2011,1,1),-3)')).toBe(40482);
    expect(c('EOMONTH(DATE(2024,1,10),1)')).toBe(c('DATE(2024,2,29)'));
  });
  it('DATEDIF', () => {
    expect(c('DATEDIF(DATE(2001,1,1),DATE(2003,1,1),"Y")')).toBe(2);
    expect(c('DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"D")')).toBe(440);
    expect(c('DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YD")')).toBe(75);
    expect(c('DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"MD")')).toBe(14);
    expect(c('DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YM")')).toBe(2);
    expect(c('DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"M")')).toBe(14);
    expect(c('DATEDIF(DATE(2002,1,1),DATE(2001,1,1),"D")')).toBe('#NUM!');
    expect(c('DATEDIF(DATE(2001,1,1),DATE(2002,1,1),"Q")')).toBe('#NUM!');
  });
  it('DAYS / DAYS360', () => {
    expect(c('DAYS("2021-03-15","2021-02-01")')).toBe(42);
    expect(c('DAYS(DATE(2021,1,1),DATE(2021,12,31))')).toBe(-364);
    expect(c('DAYS360(DATE(2011,1,1),DATE(2011,12,31))')).toBe(360);
    expect(c('DAYS360(DATE(2011,1,30),DATE(2011,2,1))')).toBe(1);
    expect(c('DAYS360(DATE(2024,2,29),DATE(2024,3,31))')).toBe(30);
    expect(c('DAYS360(DATE(2011,1,31),DATE(2011,3,31),TRUE)')).toBe(60);
  });
  it('YEARFRAC', () => {
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30))', 0.58055556);
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)', 0.57650273);
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),2)', 211 / 360);
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3)', 0.57808219);
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),4)', 0.58055556);
    near('YEARFRAC(DATE(2010,6,15),DATE(2013,2,1),1)', 962 / 365.25, 10);
    expect(c('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),5)')).toBe('#NUM!');
  });
});

describe('working days', () => {
  it('NETWORKDAYS', () => {
    expect(c('NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1))')).toBe(110);
    expect(c('NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),A1)')).toBe(109);
    expect(c('NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),A1:A3)')).toBe(107);
    expect(c('NETWORKDAYS(DATE(2013,3,1),DATE(2012,10,1))')).toBe(-110);
  });
  it('NETWORKDAYS.INTL', () => {
    expect(c('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))')).toBe(22);
    expect(c('NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))')).toBe(-21);
    expect(c('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{38719,38733})')).toBe(22);
    expect(c('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001",{38719,38733})')).toBe(20);
    expect(c('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"1111111")')).toBe('#VALUE!');
  });
  it('WORKDAY / WORKDAY.INTL', () => {
    expect(c('WORKDAY(DATE(2008,10,1),151)')).toBe(39933);
    expect(c('WORKDAY(DATE(2008,10,1),151,{39778,39786,39834})')).toBe(39938);
    expect(c('WORKDAY(DATE(2008,10,1),0)')).toBe(c('DATE(2008,10,1)'));
    expect(c('WORKDAY(DATE(2024,1,8),-1)')).toBe(c('DATE(2024,1,5)'));
    expect(c('WORKDAY.INTL(DATE(2012,1,1),30,0)')).toBe('#NUM!');
    expect(c('WORKDAY.INTL(DATE(2012,1,1),90,11)')).toBe(41013);
    expect(c('WORKDAY.INTL(DATE(2012,1,1),30,17)')).toBe(c('DATE(2012,2,5)'));
  });
  it('WORKDAY agrees with a day-by-day walk (with holidays, both directions)', () => {
    const start = 45000;
    const hol = [45010, 45011, 45020, 45100, 45101, 45300];
    const holArr = '{' + hol.join(',') + '}';
    for (const days of [1, 5, 6, 13, 40, 200, -1, -7, -33, -150]) {
      let d = start;
      let left = Math.abs(days);
      const dir = Math.sign(days);
      while (left > 0) {
        d += dir;
        const wd = ((((d - 1) % 7) + 7) % 7) + 1; // 1 = Sunday
        if (wd !== 1 && wd !== 7 && !hol.includes(d)) left--;
      }
      expect(c(`WORKDAY(${start},${days},${holArr})`)).toBe(d);
    }
  });
});

describe('text to date/time', () => {
  it('DATEVALUE / TIMEVALUE', () => {
    expect(c('DATEVALUE("8/22/2011")')).toBe(40777);
    expect(c('DATEVALUE("22-May-2011")')).toBe(40685);
    expect(c('DATEVALUE("2011-02-23 14:00")')).toBe(40597);
    expect(c('DATEVALUE("nope")')).toBe('#VALUE!');
    expect(c('DATEVALUE(40777)')).toBe('#VALUE!');
    near('TIMEVALUE("2:24 AM")', 0.1, 10);
    near('TIMEVALUE("22-Aug-2011 6:35 AM")', 0.274305556, 8);
  });
  it('TODAY / NOW are volatile serials', () => {
    const today = c('TODAY()') as number;
    expect(Number.isInteger(today)).toBe(true);
    expect((c('NOW()') as number) - today).toBeGreaterThanOrEqual(0);
  });
});

describe('1904 date system', () => {
  it('DATE/YEAR/TODAY/DATEVALUE/TEXT/EDATE follow the host date system', () => {
    const w = new TestWorkbook();
    (w.host as unknown as { date1904: boolean }).date1904 = true;
    expect(w.calc('DATE(2024,1,15)')).toBe(43844);
    expect(w.calc('YEAR(43844)')).toBe(2024);
    expect(w.calc('DAY(43844)')).toBe(15);
    expect(w.calc('DATEVALUE("2024-01-15")')).toBe(43844);
    expect(w.calc('EDATE(43844,1)')).toBe(43875);
    expect(w.calc('TEXT(43844,"yyyy-mm-dd")')).toBe('2024-01-15');
    expect(w.calc('WEEKDAY(43844)')).toBe(2); // Monday
    expect(w.calc('"2024-01-15"+0')).toBe(43844);
    const today = w.calc('TODAY()') as number;
    const now = new Date();
    expect(w.calc(`YEAR(${today})`)).toBe(now.getFullYear());
    expect(w.calc('DATE(1903,1,1)')).toBe('#NUM!');
    // the 1900 system is unaffected afterwards
    const w2 = new TestWorkbook();
    expect(w2.calc('DATE(2024,1,15)')).toBe(45306);
  });
});
