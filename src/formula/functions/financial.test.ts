import { describe, expect, it } from 'vitest';
import { TestWorkbook } from '../test-host';
import './index';

const w = new TestWorkbook();
w.set({
  A1: -10000, A2: 2750, A3: 4250, A4: 3250, A5: 2750,
  B1: '=DATE(2008,1,1)', B2: '=DATE(2008,3,1)', B3: '=DATE(2008,10,30)', B4: '=DATE(2009,2,15)', B5: '=DATE(2009,4,1)',
  C1: -70000, C2: 12000, C3: 15000, C4: 18000, C5: 21000, C6: 26000,
  D1: 'text', D2: 5,
});
w.engine.rebuild();
const c = (f: string) => w.calc(f);
const near = (f: string, v: number, digits = 2) => expect(c(f) as number).toBeCloseTo(v, digits);

describe('annuities', () => {
  it('PMT / FV / PV / NPER', () => {
    near('PMT(0.08/12,10,10000)', -1037.03);
    near('PMT(0.06/12,18*12,0,50000)', -129.08);
    near('PMT(0,10,1000)', -100, 10);
    expect(c('PMT(0.1,0,1000)')).toBe('#NUM!');
    near('FV(0.06/12,10,-200,-500,1)', 2581.4);
    near('FV(0.12/12,12,-1000)', 12682.5);
    near('FV(0,12,-100,-1000)', 2200, 10);
    near('PV(0.08/12,12*20,500)', -59777.15);
    near('PV(0,10,-100)', 1000, 10);
    near('NPER(0.12/12,-100,-1000,10000,1)', 59.6738657, 6);
    near('NPER(0.12/12,-100,-1000)', -9.57859404, 6);
    near('NPER(0,-100,1000)', 10, 10);
  });
  it('IPMT / PPMT', () => {
    near('IPMT(0.1/12,1,3*12,8000)', -66.67);
    near('IPMT(0.1,3,3,8000)', -292.45);
    near('PPMT(0.1/12,1,24,2000)', -75.62);
    near('PPMT(0.08,10,10,200000)', -27598.05);
    expect(c('IPMT(0.1,4,3,8000)')).toBe('#NUM!');
    near('IPMT(0.1,1,3,8000,0,1)', 0, 10);
    near('PPMT(0.1,2,3,8000,0,1)+IPMT(0.1,2,3,8000,0,1)', c('PMT(0.1,3,8000,0,1)') as number, 8);
  });
  it('RATE', () => {
    near('RATE(4*12,-200,8000)', 0.00770147, 7);
    near('RATE(4*12,-200,8000)*12', 0.09241767, 6);
    near('RATE(10,0,-1000,2000)', 0.0717735, 6);
    expect(c('RATE(10,100,1000)')).toBe('#NUM!');
  });
  it('CUMIPMT / CUMPRINC / EFFECT / NOMINAL', () => {
    near('CUMIPMT(0.09/12,30*12,125000,13,24,0)', -11135.23);
    near('CUMIPMT(0.09/12,30*12,125000,1,1,0)', -937.5);
    near('CUMPRINC(0.09/12,30*12,125000,13,24,0)', -934.1071234, 5);
    near('EFFECT(0.0525,4)', 0.05354267, 7);
    near('NOMINAL(0.053543,4)', 0.05250032, 7);
    expect(c('EFFECT(-1,4)')).toBe('#NUM!');
  });
});

describe('cash flows', () => {
  it('NPV / XNPV', () => {
    near('NPV(0.1,-10000,3000,4200,6800)', 1188.44);
    near('NPV(0.08,C2:C6)+C1', 1390.96);
    near('NPV(0.1,D1:D2)', 5 / 1.1, 10);
    near('XNPV(0.09,A1:A5,B1:B5)', 2086.65);
    expect(c('XNPV(0.09,A1:A5,B1:B4)')).toBe('#NUM!');
  });
  it('IRR / XIRR', () => {
    near('IRR(C1:C6)', 0.086631, 6);
    near('IRR(C1:C5)', -0.021245, 6);
    near('IRR({-70000,12000,15000},-0.1)', -0.443507, 6);
    expect(c('IRR({1,2,3})')).toBe('#NUM!');
    near('XIRR(A1:A5,B1:B5)', 0.373362535, 6);
    near('XIRR(A1:A5,B1:B5,0.5)', 0.373362535, 6);
    expect(c('XIRR({1,2},{39448,39508})')).toBe('#NUM!');
  });
});

describe('depreciation', () => {
  it('SLN / SYD', () => {
    expect(c('SLN(30000,7500,10)')).toBe(2250);
    expect(c('SLN(1,1,0)')).toBe('#DIV/0!');
    expect(c('SYD(30000,7500,10,1)')).toBeCloseTo(4090.91, 2);
    expect(c('SYD(30000,7500,10,10)')).toBeCloseTo(409.09, 2);
  });
  it('DB', () => {
    near('DB(1000000,100000,6,1,7)', 186083.33);
    near('DB(1000000,100000,6,2,7)', 259639.42);
    near('DB(1000000,100000,6,3,7)', 176814.44);
    near('DB(1000000,100000,6,7,7)', 15845.1);
    expect(c('DB(1000000,100000,6,8,7)')).toBe('#NUM!');
    near('DB(1000,100,5,5)', 1000 * 0.369 * 0.631 ** 4, 6);
  });
  it('DDB', () => {
    near('DDB(2400,300,10*365,1)', 1.32);
    near('DDB(2400,300,10*12,1,2)', 40);
    near('DDB(2400,300,10,1,2)', 480);
    near('DDB(2400,300,10,2,1.5)', 306);
    near('DDB(2400,300,10,10)', 22.12);
    expect(c('DDB(2400,300,10,11)')).toBe('#NUM!');
  });
  it('propagates argument errors', () => {
    expect(c('PMT("x",10,100)')).toBe('#VALUE!');
    expect(c('NPV(0.1,1/0)')).toBe('#DIV/0!');
  });
});
