import { error } from '../formula-values';
import type { FormulaExpression } from '../../core/formula-references';
import { datetimeFunctions } from './datetime';
import { engineeringFunctions } from './engineering';
import { dynamicArrayFunctions } from './dynamic-array';
import { financialFunctions } from './financial';
import { infoFunctions } from './info';
import { logicalFunctions } from './logical';
import { lookupFunctions } from './lookup';
import { mathFunctions } from './math';
import { shapingFunctions } from './shaping';
import { distributionFunctions } from './distributions';
import { databaseFunctions } from './database';
import { regexFunctions } from './regex';
import { extendedTextFunctions } from './text-extended';
import { workbookInfoFunctions } from './workbook-info';
import { compatibilityFunctions } from './compatibility';
import { statisticalFunctions } from './statistical';
import { textFunctions } from './text';
import type { FunctionContext, FunctionSignature, FunctionSpec } from './types';

export const ribbonInsertFunctions = [
  'SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'IF', 'AND', 'OR', 'NOT', 'IFERROR',
  'ABS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'SUMIF', 'COUNTIF', 'LEFT', 'RIGHT', 'MID',
  'LEN', 'TRIM', 'UPPER', 'LOWER', 'DATE', 'YEAR', 'MONTH', 'DAY', 'TODAY', 'VLOOKUP', 'SUBTOTAL',
] as const;

export const nativeFunctions = [
  ...ribbonInsertFunctions,
  'LET', 'LAMBDA', 'ISOMITTED', 'MAP', 'REDUCE', 'SCAN', 'BYROW', 'BYCOL', 'MAKEARRAY',
  'IFS', 'SWITCH', 'XOR', 'IFNA', 'TRUE', 'FALSE',
  'ISBLANK', 'ISERR', 'ISERROR', 'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISTEXT',
  'ISFORMULA', 'ISREF', 'ISEVEN', 'ISODD', 'ERROR.TYPE', 'N', 'NA', 'TYPE',
  'XLOOKUP', 'XMATCH', 'INDEX', 'MATCH', 'GETPIVOTDATA', 'HLOOKUP', 'LOOKUP', 'CHOOSE',
  'OFFSET', 'INDIRECT', 'ROW', 'ROWS', 'COLUMN', 'COLUMNS', 'ADDRESS', 'AREAS', 'FORMULATEXT', 'HYPERLINK',
  'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'VSTACK', 'HSTACK',
  'TOROW', 'TOCOL', 'WRAPROWS', 'WRAPCOLS', 'TAKE', 'DROP', 'CHOOSEROWS', 'CHOOSECOLS', 'EXPAND', 'TEXTSPLIT',
  'GROUPBY', 'PIVOTBY', 'PERCENTOF', 'TRIMRANGE',
  // Wave B Math & Aggregates (+42)
  'SUMIFS', 'SUMPRODUCT', 'AGGREGATE', 'PRODUCT', 'INT', 'TRUNC', 'MOD', 'POWER', 'SQRT', 'SIGN', 'RAND', 'RANDBETWEEN',
  'CEILING', 'CEILING.MATH', 'FLOOR', 'FLOOR.MATH', 'MROUND', 'EXP', 'LN', 'LOG', 'LOG10', 'PI',
  'SIN', 'COS', 'TAN', 'ASIN', 'ACOS', 'ATAN', 'ATAN2', 'DEGREES', 'RADIANS',
  'FACT', 'COMBIN', 'PERMUT', 'GCD', 'LCM', 'QUOTIENT', 'EVEN', 'ODD', 'SUMSQ', 'MMULT', 'TRANSPOSE',
  'SINH', 'COSH', 'TANH', 'ASINH', 'ACOSH', 'ATANH', 'CSC', 'CSCH', 'SEC', 'SECH', 'COT', 'COTH', 'ACOT', 'ACOTH',
  'SQRTPI', 'FACTDOUBLE', 'MULTINOMIAL', 'COMBINA', 'PERMUTATIONA', 'BASE', 'DECIMAL', 'ARABIC', 'ROMAN',
  'SERIESSUM', 'SUMX2MY2', 'SUMX2PY2', 'SUMXMY2', 'CEILING.PRECISE', 'FLOOR.PRECISE', 'ISO.CEILING',
  'MUNIT', 'MDETERM', 'MINVERSE',
  // Sprint 2.2 Engineering (+54)
  'BIN2DEC', 'BIN2HEX', 'BIN2OCT', 'DEC2BIN', 'DEC2HEX', 'DEC2OCT', 'HEX2BIN', 'HEX2DEC', 'HEX2OCT', 'OCT2BIN', 'OCT2DEC', 'OCT2HEX',
  'BITAND', 'BITOR', 'BITXOR', 'BITLSHIFT', 'BITRSHIFT',
  'COMPLEX', 'IMABS', 'IMAGINARY', 'IMREAL', 'IMARGUMENT', 'IMCONJUGATE', 'IMSUM', 'IMSUB', 'IMPRODUCT', 'IMDIV', 'IMPOWER', 'IMSQRT',
  'IMEXP', 'IMLN', 'IMLOG10', 'IMLOG2', 'IMSIN', 'IMSINH', 'IMCOS', 'IMCOSH', 'IMTAN', 'IMCSC', 'IMCSCH', 'IMSEC', 'IMSECH', 'IMCOT',
  'BESSELI', 'BESSELJ', 'BESSELK', 'BESSELY', 'ERF', 'ERF.PRECISE', 'ERFC', 'ERFC.PRECISE', 'DELTA', 'GESTEP', 'CONVERT',
  // Wave B Text (+25)
  'CONCAT', 'CONCATENATE', 'TEXTJOIN', 'TEXT', 'VALUE', 'NUMBERVALUE', 'FIND', 'SEARCH',
  'SUBSTITUTE', 'REPLACE', 'REPT', 'PROPER', 'EXACT', 'CLEAN', 'CHAR', 'CODE', 'UNICODE', 'UNICHAR',
  'T', 'TEXTBEFORE', 'TEXTAFTER', 'VALUETOTEXT', 'ARRAYTOTEXT', 'FIXED', 'DOLLAR',
  // Wave B Date & Time (+20)
  'NOW', 'TIME', 'HOUR', 'MINUTE', 'SECOND', 'DATEVALUE', 'TIMEVALUE', 'EDATE', 'EOMONTH',
  'DATEDIF', 'DAYS', 'DAYS360', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM',
  'WORKDAY', 'WORKDAY.INTL', 'NETWORKDAYS', 'NETWORKDAYS.INTL', 'YEARFRAC',
  // Wave B Statistical (+27)
  'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MAXIFS', 'MINIFS', 'COUNTBLANK', 'MEDIAN', 'MODE', 'MODE.SNGL',
  'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'LARGE', 'SMALL', 'RANK', 'RANK.EQ', 'RANK.AVG',
  'PERCENTILE.INC', 'PERCENTILE.EXC', 'QUARTILE.INC', 'QUARTILE.EXC',
  'CORREL', 'COVARIANCE.S', 'SLOPE', 'INTERCEPT', 'FORECAST.LINEAR',
  // Sprint 2.3 distributions, tests, regression, and ETS (+77)
  'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV',
  'T.DIST', 'T.DIST.2T', 'T.DIST.RT', 'T.INV', 'T.INV.2T',
  'CHISQ.DIST', 'CHISQ.DIST.RT', 'CHISQ.INV', 'CHISQ.INV.RT',
  'F.DIST', 'F.DIST.RT', 'F.INV', 'F.INV.RT',
  'BETA.DIST', 'BETA.INV', 'GAMMA', 'GAMMA.DIST', 'GAMMA.INV', 'GAMMALN', 'GAMMALN.PRECISE', 'GAUSS', 'PHI',
  'EXPON.DIST', 'WEIBULL.DIST', 'LOGNORM.DIST', 'LOGNORM.INV',
  'BINOM.DIST', 'BINOM.DIST.RANGE', 'BINOM.INV', 'NEGBINOM.DIST', 'HYPGEOM.DIST', 'POISSON.DIST',
  'Z.TEST', 'T.TEST', 'CHISQ.TEST', 'F.TEST', 'CONFIDENCE.NORM', 'CONFIDENCE.T',
  'AVEDEV', 'DEVSQ', 'GEOMEAN', 'HARMEAN', 'TRIMMEAN', 'KURT', 'SKEW', 'SKEW.P',
  'FISHER', 'FISHERINV', 'STANDARDIZE', 'PROB', 'FREQUENCY', 'MODE.MULT',
  'PERCENTRANK.INC', 'PERCENTRANK.EXC', 'COVARIANCE.P', 'PEARSON', 'RSQ', 'STEYX',
  'AVERAGEA', 'MAXA', 'MINA', 'STDEVA', 'STDEVPA', 'VARA', 'VARPA',
  'LINEST', 'LOGEST', 'TREND', 'GROWTH',
  'FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY', 'FORECAST.ETS.STAT',
  // Wave B Financial (+14)
  'PMT', 'PV', 'FV', 'NPV', 'XNPV', 'IRR', 'XIRR', 'RATE', 'NPER', 'IPMT', 'PPMT', 'SLN', 'DB', 'DDB',
  // Sprint 2.4 extended financial functions (+41)
  'SYD', 'VDB', 'AMORDEGRC', 'AMORLINC', 'MIRR', 'FVSCHEDULE', 'PDURATION', 'RRI', 'ISPMT',
  'CUMIPMT', 'CUMPRINC', 'EFFECT', 'NOMINAL', 'DOLLARDE', 'DOLLARFR',
  'ACCRINT', 'ACCRINTM', 'DISC', 'DURATION', 'MDURATION', 'INTRATE', 'PRICE', 'PRICEDISC',
  'PRICEMAT', 'ODDFPRICE', 'ODDFYIELD', 'ODDLPRICE', 'ODDLYIELD', 'RECEIVED',
  'TBILLEQ', 'TBILLPRICE', 'TBILLYIELD', 'YIELD', 'YIELDDISC', 'YIELDMAT',
  'COUPDAYBS', 'COUPDAYS', 'COUPDAYSNC', 'COUPNCD', 'COUPNUM', 'COUPPCD',
  // Sprint 2.5 database functions (+12)
  'DAVERAGE', 'DCOUNT', 'DCOUNTA', 'DGET', 'DMAX', 'DMIN', 'DPRODUCT',
  'DSTDEV', 'DSTDEVP', 'DSUM', 'DVAR', 'DVARP',
  // Sprint 2.5 regex and extended text (+19)
  'REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE',
  'ENCODEURL', 'BAHTTEXT', 'ASC', 'DBCS', 'JIS', 'PHONETIC',
  'FINDB', 'SEARCHB', 'LEFTB', 'RIGHTB', 'MIDB', 'LENB', 'REPLACEB',
  // Sprint 2.5 workbook information (+4)
  'CELL', 'INFO', 'SHEET', 'SHEETS',
  // Sprint 2.5 legacy compatibility aliases (+37)
  'BETADIST', 'BETAINV', 'BINOMDIST', 'CHIDIST', 'CHIINV', 'CHITEST', 'CONFIDENCE', 'COVAR',
  'CRITBINOM', 'EXPONDIST', 'FDIST', 'FINV', 'FORECAST', 'FTEST', 'GAMMADIST', 'GAMMAINV',
  'HYPGEOMDIST', 'LOGINV', 'LOGNORMDIST', 'NEGBINOMDIST', 'NORMDIST', 'NORMINV', 'NORMSDIST',
  'NORMSINV', 'PERCENTILE', 'PERCENTRANK', 'POISSON', 'QUARTILE', 'STDEV', 'STDEVP', 'TDIST',
  'TINV', 'TTEST', 'VAR', 'VARP', 'WEIBULL', 'ZTEST',
] as const;

export type NativeFunction = typeof nativeFunctions[number];

const allSpecs: readonly FunctionSpec[] = [
  ...logicalFunctions,
  ...mathFunctions,
  ...statisticalFunctions,
  ...distributionFunctions,
  ...databaseFunctions,
  ...regexFunctions,
  ...textFunctions,
  ...extendedTextFunctions,
  ...workbookInfoFunctions,
  ...compatibilityFunctions,
  ...datetimeFunctions,
  ...lookupFunctions,
  ...financialFunctions,
  ...dynamicArrayFunctions,
  ...infoFunctions,
  ...shapingFunctions,
  ...engineeringFunctions,
];

export const functionRegistry: ReadonlyMap<string, FunctionSpec> = new Map(
  allSpecs.map(spec => [spec.name, spec]),
);

export const supportedFunctions: ReadonlySet<string> = new Set(nativeFunctions);

export function getFunctionSpec(name: string): FunctionSpec | undefined {
  return functionRegistry.get(name.toUpperCase());
}

export function isVolatileFunction(name: string): boolean {
  return getFunctionSpec(name)?.volatile === true;
}

export function functionSignature(name: string): FunctionSignature | undefined {
  return getFunctionSpec(name)?.signature;
}

export function evaluateFunction(name: string, args: readonly FormulaExpression[], ctx: FunctionContext) {
  const spec = supportedFunctions.has(name) ? functionRegistry.get(name) : undefined;
  return spec ? spec.evaluate(args, ctx) : error('#NAME?');
}
