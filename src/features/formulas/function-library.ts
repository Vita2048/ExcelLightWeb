import { functionSignature, nativeFunctions, type NativeFunction } from '../../calculation/formula-functions';

export type FunctionLibraryCategory =
  | 'Financial'
  | 'Logical'
  | 'Text'
  | 'Date & Time'
  | 'Lookup & Reference'
  | 'Math & Trig'
  | 'Statistical'
  | 'Information'
  | 'Engineering';

export type InsertFunctionFilter = 'Most Recently Used' | 'All' | FunctionLibraryCategory;

export const topLibraryCategories: readonly FunctionLibraryCategory[] = [
  'Financial',
  'Logical',
  'Text',
  'Date & Time',
  'Lookup & Reference',
  'Math & Trig',
];

export const moreLibraryCategories: readonly FunctionLibraryCategory[] = [
  'Statistical',
  'Engineering',
  'Information',
];

export const allLibraryCategories: readonly FunctionLibraryCategory[] = [
  ...topLibraryCategories,
  ...moreLibraryCategories,
];

export const dialogCategoryOptions: readonly InsertFunctionFilter[] = [
  'Most Recently Used',
  'All',
  'Financial',
  'Date & Time',
  'Math & Trig',
  'Statistical',
  'Lookup & Reference',
  'Text',
  'Logical',
  'Information',
  'Engineering',
];

export const defaultRecentFunctions: readonly NativeFunction[] = [
  'SUM',
  'AVERAGE',
  'IF',
  'XLOOKUP',
  'VLOOKUP',
  'FILTER',
  'COUNT',
  'MAX',
  'SUMIF',
  'TEXTJOIN',
];

export const maxRecentFunctions = 10;

interface FunctionMetadata {
  readonly category: FunctionLibraryCategory;
  readonly description: string;
}

const catalog: Record<NativeFunction, FunctionMetadata> = {
  // Financial
  DB: { category: 'Financial', description: 'Returns depreciation of an asset using the fixed-declining balance method.' },
  DDB: { category: 'Financial', description: 'Returns depreciation of an asset using the double-declining balance method.' },
  FV: { category: 'Financial', description: 'Returns the future value of an investment based on periodic, constant payments.' },
  IPMT: { category: 'Financial', description: 'Returns the interest payment for a given period of an investment.' },
  IRR: { category: 'Financial', description: 'Returns the internal rate of return for a series of periodic cash flows.' },
  NPER: { category: 'Financial', description: 'Returns the number of periods for an investment.' },
  NPV: { category: 'Financial', description: 'Returns the net present value of an investment from a discount rate and cash flows.' },
  PMT: { category: 'Financial', description: 'Calculates the payment for a loan based on constant payments and interest rate.' },
  PPMT: { category: 'Financial', description: 'Returns the payment on the principal for a given investment period.' },
  PV: { category: 'Financial', description: 'Returns the present value of an investment.' },
  RATE: { category: 'Financial', description: 'Returns the interest rate per period of an annuity.' },
  SLN: { category: 'Financial', description: 'Returns the straight-line depreciation of an asset for one period.' },
  XIRR: { category: 'Financial', description: 'Returns the internal rate of return for a schedule of cash flows with dates.' },
  XNPV: { category: 'Financial', description: 'Returns the net present value for a schedule of cash flows with dates.' },
  SYD: { category: 'Financial', description: 'Returns the sum-of-years\' digits depreciation of an asset for a period.' },
  VDB: { category: 'Financial', description: 'Returns depreciation of an asset between two periods using a declining balance.' },
  AMORDEGRC: { category: 'Financial', description: 'Returns French declining-balance depreciation with a life-based coefficient.' },
  AMORLINC: { category: 'Financial', description: 'Returns French straight-line depreciation for a period.' },
  MIRR: { category: 'Financial', description: 'Returns the modified internal rate of return for periodic cash flows.' },
  FVSCHEDULE: { category: 'Financial', description: 'Returns the future value of a principal after a schedule of interest rates.' },
  PDURATION: { category: 'Financial', description: 'Returns the periods needed for an investment to reach a value.' },
  RRI: { category: 'Financial', description: 'Returns the equivalent interest rate for the growth of an investment.' },
  ISPMT: { category: 'Financial', description: 'Returns the interest paid in a period of a loan with even principal payments.' },
  CUMIPMT: { category: 'Financial', description: 'Returns cumulative interest paid between two periods of a loan.' },
  CUMPRINC: { category: 'Financial', description: 'Returns cumulative principal paid between two periods of a loan.' },
  EFFECT: { category: 'Financial', description: 'Returns the effective annual interest rate from a nominal rate.' },
  NOMINAL: { category: 'Financial', description: 'Returns the nominal annual interest rate from an effective rate.' },
  DOLLARDE: { category: 'Financial', description: 'Converts a fractional dollar price to a decimal price.' },
  DOLLARFR: { category: 'Financial', description: 'Converts a decimal dollar price to a fractional price.' },
  ACCRINT: { category: 'Financial', description: 'Returns accrued interest for a security with periodic coupons.' },
  ACCRINTM: { category: 'Financial', description: 'Returns accrued interest for a security that pays interest at maturity.' },
  DISC: { category: 'Financial', description: 'Returns the discount rate of a security.' },
  DURATION: { category: 'Financial', description: 'Returns the Macaulay duration of a security with periodic coupons.' },
  MDURATION: { category: 'Financial', description: 'Returns the modified Macaulay duration of a security.' },
  INTRATE: { category: 'Financial', description: 'Returns the interest rate of a fully invested security.' },
  PRICE: { category: 'Financial', description: 'Returns the price per $100 face value of a periodic-coupon security.' },
  PRICEDISC: { category: 'Financial', description: 'Returns the price of a discounted security.' },
  PRICEMAT: { category: 'Financial', description: 'Returns the price of a security that pays interest at maturity.' },
  ODDFPRICE: { category: 'Financial', description: 'Returns the price of a security with an odd first coupon period.' },
  ODDFYIELD: { category: 'Financial', description: 'Returns the yield of a security with an odd first coupon period.' },
  ODDLPRICE: { category: 'Financial', description: 'Returns the price of a security with an odd last coupon period.' },
  ODDLYIELD: { category: 'Financial', description: 'Returns the yield of a security with an odd last coupon period.' },
  RECEIVED: { category: 'Financial', description: 'Returns the amount received at maturity for a discounted security.' },
  TBILLEQ: { category: 'Financial', description: 'Returns the bond-equivalent yield of a Treasury bill.' },
  TBILLPRICE: { category: 'Financial', description: 'Returns the price of a Treasury bill.' },
  TBILLYIELD: { category: 'Financial', description: 'Returns the yield of a Treasury bill.' },
  YIELD: { category: 'Financial', description: 'Returns the yield of a periodic-coupon security.' },
  YIELDDISC: { category: 'Financial', description: 'Returns the annual yield of a discounted security.' },
  YIELDMAT: { category: 'Financial', description: 'Returns the annual yield of a security that pays interest at maturity.' },
  COUPDAYBS: { category: 'Financial', description: 'Returns days from the previous coupon date to settlement.' },
  COUPDAYS: { category: 'Financial', description: 'Returns days in the coupon period containing settlement.' },
  COUPDAYSNC: { category: 'Financial', description: 'Returns days from settlement to the next coupon date.' },
  COUPNCD: { category: 'Financial', description: 'Returns the next coupon date after settlement.' },
  COUPNUM: { category: 'Financial', description: 'Returns the number of coupons between settlement and maturity.' },
  COUPPCD: { category: 'Financial', description: 'Returns the previous coupon date before settlement.' },

  // Logical (19)
  AND: { category: 'Logical', description: 'Returns TRUE if all of its arguments evaluate to TRUE.' },
  BYCOL: { category: 'Logical', description: 'Applies a LAMBDA to each column and returns an array of results.' },
  BYROW: { category: 'Logical', description: 'Applies a LAMBDA to each row and returns an array of results.' },
  FALSE: { category: 'Logical', description: 'Returns the logical value FALSE.' },
  IF: { category: 'Logical', description: 'Checks a condition and returns one value if TRUE, another if FALSE.' },
  IFERROR: { category: 'Logical', description: 'Returns value_if_error if a formula evaluates to an error; otherwise returns the value.' },
  IFNA: { category: 'Logical', description: 'Returns value_if_na if the expression resolves to #N/A; otherwise returns the value.' },
  IFS: { category: 'Logical', description: 'Checks multiple conditions in order and returns the value for the first TRUE result.' },
  LAMBDA: { category: 'Logical', description: 'Creates a reusable custom function defined by parameter names and a calculation.' },
  LET: { category: 'Logical', description: 'Assigns names to calculation results for reuse within a formula.' },
  MAKEARRAY: { category: 'Logical', description: 'Creates an array of a specified size by applying a LAMBDA calculation.' },
  MAP: { category: 'Logical', description: 'Applies a LAMBDA to each element in one or more arrays to return a new array.' },
  NOT: { category: 'Logical', description: 'Reverses the logical value of its argument.' },
  OR: { category: 'Logical', description: 'Returns TRUE if any argument evaluates to TRUE.' },
  REDUCE: { category: 'Logical', description: 'Reduces an array to a single accumulated value using a LAMBDA.' },
  SCAN: { category: 'Logical', description: 'Scans an array and returns each intermediate accumulated value via a LAMBDA.' },
  SWITCH: { category: 'Logical', description: 'Evaluates an expression against a list of values and returns the matching result.' },
  TRUE: { category: 'Logical', description: 'Returns the logical value TRUE.' },
  XOR: { category: 'Logical', description: 'Returns TRUE if an odd number of arguments evaluate to TRUE.' },

  // Text
  REGEXTEST: { category: 'Text', description: 'Tests whether text matches a regular expression.' },
  REGEXEXTRACT: { category: 'Text', description: 'Extracts text matching a regular expression.' },
  REGEXREPLACE: { category: 'Text', description: 'Replaces text matching a regular expression.' },
  ENCODEURL: { category: 'Text', description: 'Returns a URL-encoded string.' },
  BAHTTEXT: { category: 'Text', description: 'Converts a number to Thai text with a baht suffix.' },
  ASC: { category: 'Text', description: 'Converts full-width characters to half-width characters.' },
  DBCS: { category: 'Text', description: 'Converts half-width characters to full-width characters.' },
  JIS: { category: 'Text', description: 'Converts half-width characters to full-width characters.' },
  PHONETIC: { category: 'Text', description: 'Extracts phonetic (furigana) characters from a text reference.' },
  FINDB: { category: 'Text', description: 'Finds text within text and returns its byte position.' },
  SEARCHB: { category: 'Text', description: 'Finds text within text by byte position, ignoring case.' },
  LEFTB: { category: 'Text', description: 'Returns the leftmost bytes from a text value.' },
  RIGHTB: { category: 'Text', description: 'Returns the rightmost bytes from a text value.' },
  MIDB: { category: 'Text', description: 'Returns bytes from the middle of a text value.' },
  LENB: { category: 'Text', description: 'Returns the number of bytes in a text value.' },
  REPLACEB: { category: 'Text', description: 'Replaces bytes within a text value.' },
  ARRAYTOTEXT: { category: 'Text', description: 'Returns an array of text values from any specified range.' },
  CHAR: { category: 'Text', description: 'Returns the character specified by a Windows-1252 code number.' },
  CLEAN: { category: 'Text', description: 'Removes all nonprintable control characters from text.' },
  CODE: { category: 'Text', description: 'Returns the numeric code for the first character in a text string.' },
  CONCAT: { category: 'Text', description: 'Combines text from multiple ranges and strings.' },
  CONCATENATE: { category: 'Text', description: 'Joins several text strings into one text string.' },
  DOLLAR: { category: 'Text', description: 'Formats a number as text using currency formatting.' },
  EXACT: { category: 'Text', description: 'Checks whether two text strings are identical, including case.' },
  FIND: { category: 'Text', description: 'Finds one text string within another (case-sensitive).' },
  FIXED: { category: 'Text', description: 'Formats a number as text with a fixed number of decimals.' },
  LEFT: { category: 'Text', description: 'Returns the specified number of characters from the start of a text string.' },
  LEN: { category: 'Text', description: 'Returns the number of characters in a text string.' },
  LOWER: { category: 'Text', description: 'Converts all uppercase letters in a text string to lowercase.' },
  MID: { category: 'Text', description: 'Returns characters from the middle of a text string given a starting position.' },
  NUMBERVALUE: { category: 'Text', description: 'Converts text to a number in a locale-independent way using explicit separators.' },
  PROPER: { category: 'Text', description: 'Capitalizes the first letter of each word in a text string.' },
  REPLACE: { category: 'Text', description: 'Replaces part of a text string with a different text string by position.' },
  REPT: { category: 'Text', description: 'Repeats text a given number of times.' },
  RIGHT: { category: 'Text', description: 'Returns the specified number of characters from the end of a text string.' },
  SEARCH: { category: 'Text', description: 'Finds text within another string using wildcards (case-insensitive).' },
  SUBSTITUTE: { category: 'Text', description: 'Substitutes new text for existing text in a text string.' },
  T: { category: 'Text', description: 'Returns the text referred to by a value, or empty text if not a string.' },
  TEXT: { category: 'Text', description: 'Formats a number and converts it to text according to a format code.' },
  TEXTAFTER: { category: 'Text', description: 'Returns text that occurs after a given delimiter.' },
  TEXTBEFORE: { category: 'Text', description: 'Returns text that occurs before a given delimiter.' },
  TEXTJOIN: { category: 'Text', description: 'Combines text from ranges or strings with a delimiter, optionally skipping blanks.' },
  TEXTSPLIT: { category: 'Text', description: 'Splits text strings by column and row delimiters into a spilled array.' },
  TRIM: { category: 'Text', description: 'Removes extra leading, trailing, and repeated spaces from text.' },
  UNICHAR: { category: 'Text', description: 'Returns the Unicode character referenced by a numeric code point.' },
  UNICODE: { category: 'Text', description: 'Returns the Unicode code point of the first character of text.' },
  UPPER: { category: 'Text', description: 'Converts text to uppercase.' },
  VALUE: { category: 'Text', description: 'Converts a text string that represents a number, date, or time into a number.' },
  VALUETOTEXT: { category: 'Text', description: 'Returns text representing any scalar value in concise or strict form.' },

  // Date & Time (25)
  DATE: { category: 'Date & Time', description: 'Returns the Excel serial number for a specified year, month, and day.' },
  DATEDIF: { category: 'Date & Time', description: 'Calculates the number of days, months, or years between two dates.' },
  DATEVALUE: { category: 'Date & Time', description: 'Converts a date stored as text into an Excel date serial number.' },
  DAY: { category: 'Date & Time', description: 'Returns the day of the month (1–31) from a date serial number.' },
  DAYS: { category: 'Date & Time', description: 'Returns the number of days between two dates.' },
  DAYS360: { category: 'Date & Time', description: 'Calculates the number of days between two dates based on a 360-day year.' },
  EDATE: { category: 'Date & Time', description: 'Returns the date serial number a given number of months before or after start_date.' },
  EOMONTH: { category: 'Date & Time', description: 'Returns the last day of the month a specified number of months from start_date.' },
  HOUR: { category: 'Date & Time', description: 'Returns the hour component (0–23) of a time serial value.' },
  ISOWEEKNUM: { category: 'Date & Time', description: 'Returns the ISO 8601 week number of the year for a given date.' },
  MINUTE: { category: 'Date & Time', description: 'Returns the minute component (0–59) of a time serial value.' },
  MONTH: { category: 'Date & Time', description: 'Returns the month of the year (1–12) from a date serial number.' },
  NETWORKDAYS: { category: 'Date & Time', description: 'Returns the number of whole workdays between two dates.' },
  'NETWORKDAYS.INTL': { category: 'Date & Time', description: 'Returns the number of whole workdays between two dates with custom weekends.' },
  NOW: { category: 'Date & Time', description: 'Returns the current date and time serial number.' },
  SECOND: { category: 'Date & Time', description: 'Returns the second component (0–59) of a time serial value.' },
  TIME: { category: 'Date & Time', description: 'Returns the decimal time serial for a specified hour, minute, and second.' },
  TIMEVALUE: { category: 'Date & Time', description: 'Converts a time stored as text into a decimal time serial number.' },
  TODAY: { category: 'Date & Time', description: 'Returns the current date serial number.' },
  WEEKDAY: { category: 'Date & Time', description: 'Returns a number identifying the day of the week for a date.' },
  WEEKNUM: { category: 'Date & Time', description: 'Returns the week number in the year for a given date.' },
  WORKDAY: { category: 'Date & Time', description: 'Returns the date a given number of working days before or after start_date.' },
  'WORKDAY.INTL': { category: 'Date & Time', description: 'Returns the date a number of working days away with custom weekend days.' },
  YEAR: { category: 'Date & Time', description: 'Returns the year (1900–9999) corresponding to a date serial number.' },
  YEARFRAC: { category: 'Date & Time', description: 'Calculates the fraction of a year represented by whole days between two dates.' },

  // Lookup & Reference (38)
  ADDRESS: { category: 'Lookup & Reference', description: 'Creates a cell address string from row and column numbers.' },
  AREAS: { category: 'Lookup & Reference', description: 'Returns the number of rectangular areas in a reference.' },
  CHOOSE: { category: 'Lookup & Reference', description: 'Uses index_num to select and return a value from the list of arguments.' },
  CHOOSECOLS: { category: 'Lookup & Reference', description: 'Returns the specified columns from an array or range.' },
  CHOOSEROWS: { category: 'Lookup & Reference', description: 'Returns the specified rows from an array or range.' },
  COLUMN: { category: 'Lookup & Reference', description: 'Returns the column number of a reference or the current formula cell.' },
  COLUMNS: { category: 'Lookup & Reference', description: 'Returns the number of columns in an array or reference.' },
  DROP: { category: 'Lookup & Reference', description: 'Excludes a specified number of rows or columns from the start or end of an array.' },
  EXPAND: { category: 'Lookup & Reference', description: 'Expands or pads an array to specified row and column dimensions.' },
  FILTER: { category: 'Lookup & Reference', description: 'Filters a range of data based on criteria you define.' },
  FORMULATEXT: { category: 'Lookup & Reference', description: 'Returns a formula as a text string from the referenced cell.' },
  GETPIVOTDATA: { category: 'Lookup & Reference', description: 'Returns visible aggregated data stored in a PivotTable report.' },
  HLOOKUP: { category: 'Lookup & Reference', description: 'Searches the top row of a table and returns a value in the specified row.' },
  HSTACK: { category: 'Lookup & Reference', description: 'Appends arrays horizontally into a single wider array.' },
  HYPERLINK: { category: 'Lookup & Reference', description: 'Returns friendly text or link text for a hyperlink formula.' },
  INDEX: { category: 'Lookup & Reference', description: 'Returns a cell or slice from a range or array by row and column number.' },
  INDIRECT: { category: 'Lookup & Reference', description: 'Returns the reference specified by a text string.' },
  LOOKUP: { category: 'Lookup & Reference', description: 'Looks up a value from a one-row or one-column range or array.' },
  MATCH: { category: 'Lookup & Reference', description: 'Searches for an item in a range and returns its relative position.' },
  OFFSET: { category: 'Lookup & Reference', description: 'Returns a reference offset from a starting cell or range.' },
  ROW: { category: 'Lookup & Reference', description: 'Returns the row number of a reference or the current formula cell.' },
  ROWS: { category: 'Lookup & Reference', description: 'Returns the number of rows in an array or reference.' },
  SORT: { category: 'Lookup & Reference', description: 'Sorts the contents of a range or array.' },
  SORTBY: { category: 'Lookup & Reference', description: 'Sorts a range or array based on values in corresponding arrays.' },
  TAKE: { category: 'Lookup & Reference', description: 'Returns a specified number of contiguous rows or columns from an array.' },
  TOCOL: { category: 'Lookup & Reference', description: 'Returns an array flattened into a single column.' },
  TOROW: { category: 'Lookup & Reference', description: 'Returns an array flattened into a single row.' },
  TRANSPOSE: { category: 'Lookup & Reference', description: 'Converts a vertical range of cells to a horizontal range, or vice versa.' },
  UNIQUE: { category: 'Lookup & Reference', description: 'Returns a list of unique values or rows from a range or array.' },
  VLOOKUP: { category: 'Lookup & Reference', description: 'Searches the first column of a table and returns a value in the same row.' },
  VSTACK: { category: 'Lookup & Reference', description: 'Appends arrays vertically into a single taller array.' },
  WRAPCOLS: { category: 'Lookup & Reference', description: 'Wraps a 1D row or column of values into a 2D array by columns.' },
  WRAPROWS: { category: 'Lookup & Reference', description: 'Wraps a 1D row or column of values into a 2D array by rows.' },
  XLOOKUP: { category: 'Lookup & Reference', description: 'Searches a range or array and returns the corresponding item from another range.' },
  XMATCH: { category: 'Lookup & Reference', description: 'Searches for an item and returns its relative position with flexible match modes.' },
  GROUPBY: { category: 'Lookup & Reference', description: 'Groups rows and aggregates values with a lambda or eta function, including totals.' },
  PIVOTBY: { category: 'Lookup & Reference', description: 'Builds a pivot of row and column fields with an aggregation function and optional totals.' },
  TRIMRANGE: { category: 'Lookup & Reference', description: 'Trims blank rows and columns from the edges of a range.' },

  // Math & Trig (83)
  ABS: { category: 'Math & Trig', description: 'Returns the absolute value of a number.' },
  ACOS: { category: 'Math & Trig', description: 'Returns the arccosine of a number, in radians.' },
  AGGREGATE: { category: 'Math & Trig', description: 'Returns an aggregate calculation, optionally ignoring hidden rows or errors.' },
  ASIN: { category: 'Math & Trig', description: 'Returns the arcsine of a number, in radians.' },
  ATAN: { category: 'Math & Trig', description: 'Returns the arctangent of a number, in radians.' },
  ATAN2: { category: 'Math & Trig', description: 'Returns the arctangent from x- and y-coordinates, in radians.' },
  CEILING: { category: 'Math & Trig', description: 'Rounds a number up to the nearest multiple of significance.' },
  'CEILING.MATH': { category: 'Math & Trig', description: 'Rounds a number up to the nearest integer or multiple of significance.' },
  COMBIN: { category: 'Math & Trig', description: 'Returns the number of combinations for a given number of items.' },
  COS: { category: 'Math & Trig', description: 'Returns the cosine of an angle given in radians.' },
  DEGREES: { category: 'Math & Trig', description: 'Converts radians into degrees.' },
  EVEN: { category: 'Math & Trig', description: 'Rounds a number away from zero to the nearest even integer.' },
  EXP: { category: 'Math & Trig', description: 'Returns e raised to the power of a given number.' },
  FACT: { category: 'Math & Trig', description: 'Returns the factorial of a number.' },
  FLOOR: { category: 'Math & Trig', description: 'Rounds a number down toward zero to the nearest multiple of significance.' },
  'FLOOR.MATH': { category: 'Math & Trig', description: 'Rounds a number down to the nearest integer or multiple of significance.' },
  GCD: { category: 'Math & Trig', description: 'Returns the greatest common divisor of two or more integers.' },
  INT: { category: 'Math & Trig', description: 'Rounds a number down to the nearest integer.' },
  LCM: { category: 'Math & Trig', description: 'Returns the least common multiple of integers.' },
  LN: { category: 'Math & Trig', description: 'Returns the natural logarithm of a number.' },
  LOG: { category: 'Math & Trig', description: 'Returns the logarithm of a number to a specified base.' },
  LOG10: { category: 'Math & Trig', description: 'Returns the base-10 logarithm of a number.' },
  MMULT: { category: 'Math & Trig', description: 'Returns the matrix product of two arrays.' },
  MOD: { category: 'Math & Trig', description: 'Returns the remainder after dividing a number by a divisor.' },
  MROUND: { category: 'Math & Trig', description: 'Returns a number rounded to the desired multiple.' },
  ODD: { category: 'Math & Trig', description: 'Rounds a number away from zero to the nearest odd integer.' },
  PI: { category: 'Math & Trig', description: 'Returns the mathematical constant pi.' },
  POWER: { category: 'Math & Trig', description: 'Returns the result of a number raised to a power.' },
  PRODUCT: { category: 'Math & Trig', description: 'Multiplies all the numbers given as arguments.' },
  QUOTIENT: { category: 'Math & Trig', description: 'Returns the integer portion of a division.' },
  RADIANS: { category: 'Math & Trig', description: 'Converts degrees to radians.' },
  RAND: { category: 'Math & Trig', description: 'Returns an evenly distributed random real number greater than or equal to 0 and less than 1.' },
  RANDARRAY: { category: 'Math & Trig', description: 'Returns an array of random numbers.' },
  RANDBETWEEN: { category: 'Math & Trig', description: 'Returns a random integer between two specified numbers.' },
  ROUND: { category: 'Math & Trig', description: 'Rounds a number to a specified number of digits.' },
  ROUNDDOWN: { category: 'Math & Trig', description: 'Rounds a number down toward zero.' },
  ROUNDUP: { category: 'Math & Trig', description: 'Rounds a number up away from zero.' },
  SEQUENCE: { category: 'Math & Trig', description: 'Generates a list of sequential numbers in an array.' },
  SIGN: { category: 'Math & Trig', description: 'Returns the sign of a number: 1, 0, or -1.' },
  SIN: { category: 'Math & Trig', description: 'Returns the sine of an angle given in radians.' },
  SQRT: { category: 'Math & Trig', description: 'Returns a positive square root.' },
  SUBTOTAL: { category: 'Math & Trig', description: 'Returns a subtotal in a list or database, skipping hidden or nested subtotal rows.' },
  SUM: { category: 'Math & Trig', description: 'Adds all the numbers in the arguments or ranges.' },
  SUMIF: { category: 'Math & Trig', description: 'Adds the cells specified by a given condition or criteria.' },
  SUMIFS: { category: 'Math & Trig', description: 'Adds cells that meet multiple criteria.' },
  SUMPRODUCT: { category: 'Math & Trig', description: 'Multiplies corresponding components in arrays and returns the sum of those products.' },
  SUMSQ: { category: 'Math & Trig', description: 'Returns the sum of the squares of the arguments.' },
  TAN: { category: 'Math & Trig', description: 'Returns the tangent of an angle given in radians.' },
  TRUNC: { category: 'Math & Trig', description: 'Truncates a number to an integer or specified decimal places.' },
  ACOSH: { category: 'Math & Trig', description: 'Returns the inverse hyperbolic cosine of a number.' },
  ACOT: { category: 'Math & Trig', description: 'Returns the arccotangent of a number, in radians.' },
  ACOTH: { category: 'Math & Trig', description: 'Returns the inverse hyperbolic cotangent of a number.' },
  ARABIC: { category: 'Math & Trig', description: 'Converts a Roman numeral to an Arabic number.' },
  ASINH: { category: 'Math & Trig', description: 'Returns the inverse hyperbolic sine of a number.' },
  ATANH: { category: 'Math & Trig', description: 'Returns the inverse hyperbolic tangent of a number.' },
  BASE: { category: 'Math & Trig', description: 'Converts a number into a text representation with the given radix.' },
  'CEILING.PRECISE': { category: 'Math & Trig', description: 'Rounds a number up to the nearest multiple of significance, away from zero toward +∞.' },
  COMBINA: { category: 'Math & Trig', description: 'Returns the number of combinations with repetitions for a given number of items.' },
  COSH: { category: 'Math & Trig', description: 'Returns the hyperbolic cosine of a number.' },
  COT: { category: 'Math & Trig', description: 'Returns the cotangent of an angle given in radians.' },
  COTH: { category: 'Math & Trig', description: 'Returns the hyperbolic cotangent of a number.' },
  CSC: { category: 'Math & Trig', description: 'Returns the cosecant of an angle given in radians.' },
  CSCH: { category: 'Math & Trig', description: 'Returns the hyperbolic cosecant of a number.' },
  DECIMAL: { category: 'Math & Trig', description: 'Converts a text representation in a given radix to a decimal number.' },
  FACTDOUBLE: { category: 'Math & Trig', description: 'Returns the double factorial of a number.' },
  'FLOOR.PRECISE': { category: 'Math & Trig', description: 'Rounds a number down to the nearest multiple of significance, toward -∞.' },
  'ISO.CEILING': { category: 'Math & Trig', description: 'Rounds a number up to the nearest integer or multiple of significance.' },
  MDETERM: { category: 'Math & Trig', description: 'Returns the matrix determinant of an array.' },
  MINVERSE: { category: 'Math & Trig', description: 'Returns the inverse matrix of an array.' },
  MULTINOMIAL: { category: 'Math & Trig', description: 'Returns the multinomial of a set of numbers.' },
  MUNIT: { category: 'Math & Trig', description: 'Returns the unit matrix for the specified dimension.' },
  PERCENTOF: { category: 'Math & Trig', description: 'Returns the percentage a subset is of a total, as a ratio of their sums.' },
  PERMUTATIONA: { category: 'Math & Trig', description: 'Returns the number of permutations with repetitions for a given number of objects.' },
  ROMAN: { category: 'Math & Trig', description: 'Converts an Arabic number to a Roman numeral, in a chosen form.' },
  SEC: { category: 'Math & Trig', description: 'Returns the secant of an angle given in radians.' },
  SECH: { category: 'Math & Trig', description: 'Returns the hyperbolic secant of a number.' },
  SERIESSUM: { category: 'Math & Trig', description: 'Returns the sum of a power series based on the formula.' },
  SINH: { category: 'Math & Trig', description: 'Returns the hyperbolic sine of a number.' },
  SQRTPI: { category: 'Math & Trig', description: 'Returns the square root of a number multiplied by pi.' },
  SUMX2MY2: { category: 'Math & Trig', description: 'Returns the sum of the difference of squares of corresponding values in two arrays.' },
  SUMX2PY2: { category: 'Math & Trig', description: 'Returns the sum of the sum of squares of corresponding values in two arrays.' },
  SUMXMY2: { category: 'Math & Trig', description: 'Returns the sum of squares of differences of corresponding values in two arrays.' },
  TANH: { category: 'Math & Trig', description: 'Returns the hyperbolic tangent of a number.' },

  // Statistical
  BETADIST: { category: 'Statistical', description: 'Returns the cumulative beta probability density function (legacy).' },
  BETAINV: { category: 'Statistical', description: 'Returns the inverse of the cumulative beta probability density (legacy).' },
  BINOMDIST: { category: 'Statistical', description: 'Returns the individual term binomial distribution probability (legacy).' },
  CHIDIST: { category: 'Statistical', description: 'Returns the one-tailed probability of the chi-squared distribution (legacy).' },
  CHIINV: { category: 'Statistical', description: 'Returns the inverse of the one-tailed chi-squared probability (legacy).' },
  CHITEST: { category: 'Statistical', description: 'Returns the chi-squared test for independence (legacy).' },
  CONFIDENCE: { category: 'Statistical', description: 'Returns the confidence interval for a population mean (legacy).' },
  COVAR: { category: 'Statistical', description: 'Returns population covariance of two data sets (legacy).' },
  CRITBINOM: { category: 'Statistical', description: 'Returns the smallest binomial value with a cumulative probability (legacy).' },
  EXPONDIST: { category: 'Statistical', description: 'Returns the exponential distribution (legacy).' },
  FDIST: { category: 'Statistical', description: 'Returns the F probability distribution (legacy).' },
  FINV: { category: 'Statistical', description: 'Returns the inverse F probability distribution (legacy).' },
  FORECAST: { category: 'Statistical', description: 'Returns a linear trend value (legacy).' },
  FTEST: { category: 'Statistical', description: 'Returns the result of an F-test (legacy).' },
  GAMMADIST: { category: 'Statistical', description: 'Returns the gamma distribution (legacy).' },
  GAMMAINV: { category: 'Statistical', description: 'Returns the inverse gamma distribution (legacy).' },
  HYPGEOMDIST: { category: 'Statistical', description: 'Returns the hypergeometric distribution (legacy).' },
  LOGINV: { category: 'Statistical', description: 'Returns the inverse lognormal distribution (legacy).' },
  LOGNORMDIST: { category: 'Statistical', description: 'Returns the cumulative lognormal distribution (legacy).' },
  NEGBINOMDIST: { category: 'Statistical', description: 'Returns the negative binomial distribution (legacy).' },
  NORMDIST: { category: 'Statistical', description: 'Returns the normal distribution (legacy).' },
  NORMINV: { category: 'Statistical', description: 'Returns the inverse normal distribution (legacy).' },
  NORMSDIST: { category: 'Statistical', description: 'Returns the standard normal cumulative distribution (legacy).' },
  NORMSINV: { category: 'Statistical', description: 'Returns the inverse standard normal distribution (legacy).' },
  PERCENTILE: { category: 'Statistical', description: 'Returns the k-th percentile of a data set (legacy).' },
  PERCENTRANK: { category: 'Statistical', description: 'Returns the rank of a value as a percentage (legacy).' },
  POISSON: { category: 'Statistical', description: 'Returns the Poisson distribution (legacy).' },
  QUARTILE: { category: 'Statistical', description: 'Returns the quartile of a data set (legacy).' },
  STDEV: { category: 'Statistical', description: 'Estimates standard deviation from a sample (legacy).' },
  STDEVP: { category: 'Statistical', description: 'Calculates standard deviation of a population (legacy).' },
  TDIST: { category: 'Statistical', description: 'Returns the Student t-distribution (legacy).' },
  TINV: { category: 'Statistical', description: 'Returns the inverse of the Student t-distribution (legacy).' },
  TTEST: { category: 'Statistical', description: 'Returns the probability of a Student t-test (legacy).' },
  VAR: { category: 'Statistical', description: 'Estimates variance from a sample (legacy).' },
  VARP: { category: 'Statistical', description: 'Calculates variance of a population (legacy).' },
  WEIBULL: { category: 'Statistical', description: 'Returns the Weibull distribution (legacy).' },
  ZTEST: { category: 'Statistical', description: 'Returns the one-tailed probability of a z-test (legacy).' },
  DAVERAGE: { category: 'Statistical', description: 'Returns the average of database records that meet criteria.' },
  DCOUNT: { category: 'Statistical', description: 'Counts numeric cells in database records that meet criteria.' },
  DCOUNTA: { category: 'Statistical', description: 'Counts non-blank cells in database records that meet criteria.' },
  DGET: { category: 'Statistical', description: 'Returns the single database record that meets criteria.' },
  DMAX: { category: 'Statistical', description: 'Returns the largest value among database records that meet criteria.' },
  DMIN: { category: 'Statistical', description: 'Returns the smallest value among database records that meet criteria.' },
  DPRODUCT: { category: 'Statistical', description: 'Multiplies values in database records that meet criteria.' },
  DSTDEV: { category: 'Statistical', description: 'Estimates the standard deviation of database records that meet criteria.' },
  DSTDEVP: { category: 'Statistical', description: 'Calculates the population standard deviation of records that meet criteria.' },
  DSUM: { category: 'Statistical', description: 'Adds values in database records that meet criteria.' },
  DVAR: { category: 'Statistical', description: 'Estimates the variance of database records that meet criteria.' },
  DVARP: { category: 'Statistical', description: 'Calculates the population variance of database records that meet criteria.' },
  AVERAGE: { category: 'Statistical', description: 'Returns the arithmetic mean of its arguments.' },
  AVERAGEIF: { category: 'Statistical', description: 'Returns the average of all cells in a range that meet one criterion.' },
  AVERAGEIFS: { category: 'Statistical', description: 'Returns the average of all cells that meet multiple criteria.' },
  CORREL: { category: 'Statistical', description: 'Returns the correlation coefficient between two cell ranges or arrays.' },
  COUNT: { category: 'Statistical', description: 'Counts how many numbers are in the arguments or ranges.' },
  COUNTA: { category: 'Statistical', description: 'Counts the number of non-empty cells in a range.' },
  COUNTBLANK: { category: 'Statistical', description: 'Counts empty cells in a specified range.' },
  COUNTIF: { category: 'Statistical', description: 'Counts cells within a range that meet the given criterion.' },
  COUNTIFS: { category: 'Statistical', description: 'Counts cells that meet multiple criteria across ranges.' },
  'COVARIANCE.S': { category: 'Statistical', description: 'Returns sample covariance between two data sets.' },
  'FORECAST.LINEAR': { category: 'Statistical', description: 'Calculates a future value using linear regression.' },
  INTERCEPT: { category: 'Statistical', description: 'Calculates the y-intercept of a linear regression line.' },
  LARGE: { category: 'Statistical', description: 'Returns the k-th largest value in a data set.' },
  MAX: { category: 'Statistical', description: 'Returns the largest numeric value in a set of values.' },
  MAXIFS: { category: 'Statistical', description: 'Returns the maximum value among cells specified by multiple criteria.' },
  MEDIAN: { category: 'Statistical', description: 'Returns the median of the given numbers.' },
  MIN: { category: 'Statistical', description: 'Returns the smallest numeric value in a set of values.' },
  MINIFS: { category: 'Statistical', description: 'Returns the minimum value among cells specified by multiple criteria.' },
  MODE: { category: 'Statistical', description: 'Returns the most frequently occurring value in an array or range.' },
  'MODE.SNGL': { category: 'Statistical', description: 'Returns the most frequently occurring value in an array or range.' },
  'PERCENTILE.EXC': { category: 'Statistical', description: 'Returns the k-th percentile of values in a range, exclusive of 0 and 1.' },
  'PERCENTILE.INC': { category: 'Statistical', description: 'Returns the k-th percentile of values in a range, inclusive of 0 and 1.' },
  PERMUT: { category: 'Statistical', description: 'Returns the number of permutations for a given number of objects.' },
  'QUARTILE.EXC': { category: 'Statistical', description: 'Returns the quartile of a data set, exclusive of 0 and 1.' },
  'QUARTILE.INC': { category: 'Statistical', description: 'Returns the quartile of a data set, inclusive of 0 and 1.' },
  RANK: { category: 'Statistical', description: 'Returns the rank of a number in a list of numbers.' },
  'RANK.AVG': { category: 'Statistical', description: 'Returns the rank of a number, averaging ties.' },
  'RANK.EQ': { category: 'Statistical', description: 'Returns the rank of a number, assigning top rank to ties.' },
  SLOPE: { category: 'Statistical', description: 'Returns the slope of the linear regression line.' },
  SMALL: { category: 'Statistical', description: 'Returns the k-th smallest value in a data set.' },
  'STDEV.P': { category: 'Statistical', description: 'Calculates standard deviation based on the entire population.' },
  'STDEV.S': { category: 'Statistical', description: 'Estimates standard deviation based on a sample.' },
  'VAR.P': { category: 'Statistical', description: 'Calculates variance based on the entire population.' },
  'VAR.S': { category: 'Statistical', description: 'Estimates variance based on a sample.' },

  // Information
  'ERROR.TYPE': { category: 'Information', description: 'Returns a number corresponding to an Excel error value.' },
  CELL: { category: 'Information', description: 'Returns information about the formatting, location, or contents of a cell.' },
  INFO: { category: 'Information', description: 'Returns information about the operating environment.' },
  SHEET: { category: 'Information', description: 'Returns the sheet number of a referenced sheet.' },
  SHEETS: { category: 'Information', description: 'Returns the number of sheets in a reference or workbook.' },
  ISBLANK: { category: 'Information', description: 'Returns TRUE if the referenced cell is empty.' },
  ISERR: { category: 'Information', description: 'Returns TRUE if the value is any error other than #N/A.' },
  ISERROR: { category: 'Information', description: 'Returns TRUE if the value is any error value.' },
  ISEVEN: { category: 'Information', description: 'Returns TRUE if the number is even.' },
  ISFORMULA: { category: 'Information', description: 'Returns TRUE if the referenced cell contains a formula.' },
  ISLOGICAL: { category: 'Information', description: 'Returns TRUE if the value is a logical boolean.' },
  ISNA: { category: 'Information', description: 'Returns TRUE if the value is the #N/A error value.' },
  ISNONTEXT: { category: 'Information', description: 'Returns TRUE if the value is not text.' },
  ISNUMBER: { category: 'Information', description: 'Returns TRUE if the value is a number.' },
  ISODD: { category: 'Information', description: 'Returns TRUE if the number is odd.' },
  ISOMITTED: { category: 'Information', description: 'Checks whether a LAMBDA parameter value is missing.' },
  ISREF: { category: 'Information', description: 'Returns TRUE if the value is a reference.' },
  ISTEXT: { category: 'Information', description: 'Returns TRUE if the value is text.' },
  N: { category: 'Information', description: 'Converts a value to a number.' },
  NA: { category: 'Information', description: 'Returns the error value #N/A.' },
  TYPE: { category: 'Information', description: 'Returns a number indicating the data type of a value.' },

  // Engineering (54)
  BESSELI: { category: 'Engineering', description: 'Returns the modified Bessel function In(x).' },
  BESSELJ: { category: 'Engineering', description: 'Returns the Bessel function Jn(x).' },
  BESSELK: { category: 'Engineering', description: 'Returns the modified Bessel function Kn(x).' },
  BESSELY: { category: 'Engineering', description: 'Returns the Bessel function Yn(x).' },
  BIN2DEC: { category: 'Engineering', description: 'Converts a binary number to decimal.' },
  BIN2HEX: { category: 'Engineering', description: 'Converts a binary number to hexadecimal.' },
  BIN2OCT: { category: 'Engineering', description: 'Converts a binary number to octal.' },
  BITAND: { category: 'Engineering', description: 'Returns a bitwise AND of two numbers.' },
  BITLSHIFT: { category: 'Engineering', description: 'Returns a number shifted left by the specified bits.' },
  BITOR: { category: 'Engineering', description: 'Returns a bitwise OR of two numbers.' },
  BITRSHIFT: { category: 'Engineering', description: 'Returns a number shifted right by the specified bits.' },
  BITXOR: { category: 'Engineering', description: 'Returns a bitwise exclusive OR of two numbers.' },
  COMPLEX: { category: 'Engineering', description: 'Converts real and imaginary coefficients into a complex number.' },
  CONVERT: { category: 'Engineering', description: 'Converts a number from one measurement system to another.' },
  DEC2BIN: { category: 'Engineering', description: 'Converts a decimal number to binary.' },
  DEC2HEX: { category: 'Engineering', description: 'Converts a decimal number to hexadecimal.' },
  DEC2OCT: { category: 'Engineering', description: 'Converts a decimal number to octal.' },
  DELTA: { category: 'Engineering', description: 'Tests whether two values are equal.' },
  ERF: { category: 'Engineering', description: 'Returns the error function integrated between two limits.' },
  'ERF.PRECISE': { category: 'Engineering', description: 'Returns the error function.' },
  ERFC: { category: 'Engineering', description: 'Returns the complementary error function.' },
  'ERFC.PRECISE': { category: 'Engineering', description: 'Returns the complementary error function.' },
  GESTEP: { category: 'Engineering', description: 'Tests whether a number is greater than or equal to a threshold.' },
  HEX2BIN: { category: 'Engineering', description: 'Converts a hexadecimal number to binary.' },
  HEX2DEC: { category: 'Engineering', description: 'Converts a hexadecimal number to decimal.' },
  HEX2OCT: { category: 'Engineering', description: 'Converts a hexadecimal number to octal.' },
  IMABS: { category: 'Engineering', description: 'Returns the absolute value of a complex number.' },
  IMAGINARY: { category: 'Engineering', description: 'Returns the imaginary coefficient of a complex number.' },
  IMARGUMENT: { category: 'Engineering', description: 'Returns the argument theta of a complex number.' },
  IMCONJUGATE: { category: 'Engineering', description: 'Returns the complex conjugate of a complex number.' },
  IMCOS: { category: 'Engineering', description: 'Returns the cosine of a complex number.' },
  IMCOSH: { category: 'Engineering', description: 'Returns the hyperbolic cosine of a complex number.' },
  IMCOT: { category: 'Engineering', description: 'Returns the cotangent of a complex number.' },
  IMCSC: { category: 'Engineering', description: 'Returns the cosecant of a complex number.' },
  IMCSCH: { category: 'Engineering', description: 'Returns the hyperbolic cosecant of a complex number.' },
  IMDIV: { category: 'Engineering', description: 'Returns the quotient of two complex numbers.' },
  IMEXP: { category: 'Engineering', description: 'Returns the exponential of a complex number.' },
  IMLN: { category: 'Engineering', description: 'Returns the natural logarithm of a complex number.' },
  IMLOG10: { category: 'Engineering', description: 'Returns the base-10 logarithm of a complex number.' },
  IMLOG2: { category: 'Engineering', description: 'Returns the base-2 logarithm of a complex number.' },
  IMPOWER: { category: 'Engineering', description: 'Returns a complex number raised to a power.' },
  IMPRODUCT: { category: 'Engineering', description: 'Returns the product of complex numbers.' },
  IMREAL: { category: 'Engineering', description: 'Returns the real coefficient of a complex number.' },
  IMSEC: { category: 'Engineering', description: 'Returns the secant of a complex number.' },
  IMSECH: { category: 'Engineering', description: 'Returns the hyperbolic secant of a complex number.' },
  IMSIN: { category: 'Engineering', description: 'Returns the sine of a complex number.' },
  IMSINH: { category: 'Engineering', description: 'Returns the hyperbolic sine of a complex number.' },
  IMSQRT: { category: 'Engineering', description: 'Returns the square root of a complex number.' },
  IMSUB: { category: 'Engineering', description: 'Returns the difference of two complex numbers.' },
  IMSUM: { category: 'Engineering', description: 'Returns the sum of complex numbers.' },
  IMTAN: { category: 'Engineering', description: 'Returns the tangent of a complex number.' },
  OCT2BIN: { category: 'Engineering', description: 'Converts an octal number to binary.' },
  OCT2DEC: { category: 'Engineering', description: 'Converts an octal number to decimal.' },
  OCT2HEX: { category: 'Engineering', description: 'Converts an octal number to hexadecimal.' },
  // Sprint 2.3 statistical distributions, tests, regression, and forecasting (77)
  'NORM.DIST': { category: 'Statistical', description: 'Returns the normal distribution for a mean, standard deviation, and cumulative flag.' },
  'NORM.INV': { category: 'Statistical', description: 'Returns the inverse of the cumulative normal distribution.' },
  'NORM.S.DIST': { category: 'Statistical', description: 'Returns the standard normal distribution for a z-value.' },
  'NORM.S.INV': { category: 'Statistical', description: 'Returns the inverse of the standard normal cumulative distribution.' },
  'T.DIST': { category: 'Statistical', description: 'Returns the left-tailed Student t distribution.' },
  'T.DIST.2T': { category: 'Statistical', description: 'Returns the two-tailed Student t distribution.' },
  'T.DIST.RT': { category: 'Statistical', description: 'Returns the right-tailed Student t distribution.' },
  'T.INV': { category: 'Statistical', description: 'Returns the left-tailed inverse of the Student t distribution.' },
  'T.INV.2T': { category: 'Statistical', description: 'Returns the two-tailed inverse of the Student t distribution.' },
  'CHISQ.DIST': { category: 'Statistical', description: 'Returns the left-tailed chi-squared distribution.' },
  'CHISQ.DIST.RT': { category: 'Statistical', description: 'Returns the right-tailed chi-squared distribution.' },
  'CHISQ.INV': { category: 'Statistical', description: 'Returns the inverse of the left-tailed chi-squared distribution.' },
  'CHISQ.INV.RT': { category: 'Statistical', description: 'Returns the inverse of the right-tailed chi-squared distribution.' },
  'F.DIST': { category: 'Statistical', description: 'Returns the left-tailed F probability distribution.' },
  'F.DIST.RT': { category: 'Statistical', description: 'Returns the right-tailed F probability distribution.' },
  'F.INV': { category: 'Statistical', description: 'Returns the inverse of the left-tailed F distribution.' },
  'F.INV.RT': { category: 'Statistical', description: 'Returns the inverse of the right-tailed F distribution.' },
  'BETA.DIST': { category: 'Statistical', description: 'Returns the beta probability distribution over an optional interval.' },
  'BETA.INV': { category: 'Statistical', description: 'Returns the inverse of the cumulative beta distribution.' },
  GAMMA: { category: 'Statistical', description: 'Returns the gamma function value of a number.' },
  'GAMMA.DIST': { category: 'Statistical', description: 'Returns the gamma distribution for a shape, scale, and cumulative flag.' },
  'GAMMA.INV': { category: 'Statistical', description: 'Returns the inverse of the cumulative gamma distribution.' },
  GAMMALN: { category: 'Statistical', description: 'Returns the natural logarithm of the gamma function.' },
  'GAMMALN.PRECISE': { category: 'Statistical', description: 'Returns the natural logarithm of the gamma function.' },
  GAUSS: { category: 'Statistical', description: 'Returns the probability that a standard normal value is between zero and z.' },
  PHI: { category: 'Statistical', description: 'Returns the density of the standard normal distribution.' },
  'EXPON.DIST': { category: 'Statistical', description: 'Returns the exponential distribution for a rate and cumulative flag.' },
  'WEIBULL.DIST': { category: 'Statistical', description: 'Returns the Weibull distribution for a shape, scale, and cumulative flag.' },
  'LOGNORM.DIST': { category: 'Statistical', description: 'Returns the lognormal distribution of a positive number.' },
  'LOGNORM.INV': { category: 'Statistical', description: 'Returns the inverse of the cumulative lognormal distribution.' },
  'BINOM.DIST': { category: 'Statistical', description: 'Returns the individual or cumulative binomial probability.' },
  'BINOM.DIST.RANGE': { category: 'Statistical', description: 'Returns the probability of a range of binomial outcomes.' },
  'BINOM.INV': { category: 'Statistical', description: 'Returns the smallest number of successes for a cumulative binomial criterion.' },
  'NEGBINOM.DIST': { category: 'Statistical', description: 'Returns the negative binomial probability of failures before a number of successes.' },
  'HYPGEOM.DIST': { category: 'Statistical', description: 'Returns the hypergeometric probability of a sample drawn without replacement.' },
  'POISSON.DIST': { category: 'Statistical', description: 'Returns the Poisson probability for a mean and cumulative flag.' },
  'Z.TEST': { category: 'Statistical', description: 'Returns the one-tailed probability of a z-test for a sample mean.' },
  'T.TEST': { category: 'Statistical', description: 'Returns the probability of a paired or two-sample Student t-test.' },
  'CHISQ.TEST': { category: 'Statistical', description: 'Returns the chi-squared test of independence for observed and expected ranges.' },
  'F.TEST': { category: 'Statistical', description: 'Returns the two-tailed probability that two samples have the same variance.' },
  'CONFIDENCE.NORM': { category: 'Statistical', description: 'Returns the half-width of a normal confidence interval for a population mean.' },
  'CONFIDENCE.T': { category: 'Statistical', description: 'Returns the half-width of a Student t confidence interval for a population mean.' },
  AVEDEV: { category: 'Statistical', description: 'Returns the average of the absolute deviations from the mean.' },
  DEVSQ: { category: 'Statistical', description: 'Returns the sum of squares of deviations from the mean.' },
  GEOMEAN: { category: 'Statistical', description: 'Returns the geometric mean of positive numbers.' },
  HARMEAN: { category: 'Statistical', description: 'Returns the harmonic mean of positive numbers.' },
  TRIMMEAN: { category: 'Statistical', description: 'Returns the mean of a data set after excluding a fraction of the tails.' },
  KURT: { category: 'Statistical', description: 'Returns the excess kurtosis of a sample.' },
  SKEW: { category: 'Statistical', description: 'Returns the skewness of a sample.' },
  'SKEW.P': { category: 'Statistical', description: 'Returns the skewness of a population.' },
  FISHER: { category: 'Statistical', description: 'Returns the Fisher transformation of a correlation coefficient.' },
  FISHERINV: { category: 'Statistical', description: 'Returns the inverse of the Fisher transformation.' },
  STANDARDIZE: { category: 'Statistical', description: 'Returns a normalized value from a mean and standard deviation.' },
  PROB: { category: 'Statistical', description: 'Returns the probability that values fall between a lower and upper limit.' },
  FREQUENCY: { category: 'Statistical', description: 'Counts how many values fall into each bin, plus one overflow bin.' },
  'MODE.MULT': { category: 'Statistical', description: 'Returns a vertical array of the most frequently occurring numbers.' },
  'PERCENTRANK.INC': { category: 'Statistical', description: 'Returns the inclusive percentile rank of a value in a data set.' },
  'PERCENTRANK.EXC': { category: 'Statistical', description: 'Returns the exclusive percentile rank of a value in a data set.' },
  'COVARIANCE.P': { category: 'Statistical', description: 'Returns the population covariance of two data sets.' },
  PEARSON: { category: 'Statistical', description: 'Returns the Pearson correlation coefficient of two data sets.' },
  RSQ: { category: 'Statistical', description: 'Returns the square of the Pearson correlation coefficient.' },
  STEYX: { category: 'Statistical', description: 'Returns the standard error of the predicted y-value for a regression.' },
  AVERAGEA: { category: 'Statistical', description: 'Returns the average of values, counting text as zero and booleans as numbers.' },
  MAXA: { category: 'Statistical', description: 'Returns the largest value, counting text as zero and booleans as numbers.' },
  MINA: { category: 'Statistical', description: 'Returns the smallest value, counting text as zero and booleans as numbers.' },
  STDEVA: { category: 'Statistical', description: 'Estimates standard deviation from a sample that counts text and booleans.' },
  STDEVPA: { category: 'Statistical', description: 'Calculates population standard deviation, counting text and booleans.' },
  VARA: { category: 'Statistical', description: 'Estimates variance from a sample that counts text and booleans.' },
  VARPA: { category: 'Statistical', description: 'Calculates population variance, counting text and booleans.' },
  LINEST: { category: 'Statistical', description: 'Returns the statistics of a least-squares straight line.' },
  LOGEST: { category: 'Statistical', description: 'Returns the statistics of an exponential curve fitted by least squares.' },
  TREND: { category: 'Statistical', description: 'Returns values along a linear trend fitted to known data.' },
  GROWTH: { category: 'Statistical', description: 'Returns values along an exponential growth trend fitted to known data.' },
  'FORECAST.ETS': { category: 'Statistical', description: 'Returns a future value from exponential triple smoothing of a timeline.' },
  'FORECAST.ETS.CONFINT': { category: 'Statistical', description: 'Returns the confidence interval width of an exponential triple smoothing forecast.' },
  'FORECAST.ETS.SEASONALITY': { category: 'Statistical', description: 'Returns the length of the repeating pattern detected in a timeline.' },
  'FORECAST.ETS.STAT': { category: 'Statistical', description: 'Returns a smoothing parameter or accuracy statistic from exponential triple smoothing.' },
};

const sortedAllFunctions: readonly NativeFunction[] = [...nativeFunctions].sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));

export const functionsByCategory: Readonly<Record<FunctionLibraryCategory, readonly NativeFunction[]>> = {
  Financial: sortedAllFunctions.filter(name => catalog[name].category === 'Financial'),
  Logical: sortedAllFunctions.filter(name => catalog[name].category === 'Logical'),
  Text: sortedAllFunctions.filter(name => catalog[name].category === 'Text'),
  'Date & Time': sortedAllFunctions.filter(name => catalog[name].category === 'Date & Time'),
  'Lookup & Reference': sortedAllFunctions.filter(name => catalog[name].category === 'Lookup & Reference'),
  'Math & Trig': sortedAllFunctions.filter(name => catalog[name].category === 'Math & Trig'),
  Statistical: sortedAllFunctions.filter(name => catalog[name].category === 'Statistical'),
  Information: sortedAllFunctions.filter(name => catalog[name].category === 'Information'),
  Engineering: sortedAllFunctions.filter(name => catalog[name].category === 'Engineering'),
};

export function functionCategory(name: NativeFunction): FunctionLibraryCategory {
  return catalog[name].category;
}

export function functionDescription(name: NativeFunction): string {
  return catalog[name].description;
}

export function functionSignatureText(name: NativeFunction, separator: ',' | ';' = ','): string {
  const sig = functionSignature(name);
  if (!sig) return `${name}()`;
  const [params, variadic] = sig;
  const list = variadic ? [...params, '…'] : params;
  return `${name}(${list.join(separator + ' ')})`;
}

const nativeSet = new Set<string>(nativeFunctions);

export function sanitizeRecentFunctions(stored: readonly string[] | undefined): readonly NativeFunction[] {
  if (!stored || !stored.length) return defaultRecentFunctions;
  const valid = stored.filter((name): name is NativeFunction => nativeSet.has(name));
  return valid.length ? valid.slice(0, maxRecentFunctions) : defaultRecentFunctions;
}

export function recordRecentFunction(current: readonly NativeFunction[], inserted: NativeFunction): readonly NativeFunction[] {
  return [inserted, ...current.filter(name => name !== inserted)].slice(0, maxRecentFunctions);
}

export function searchFunctions(
  query: string,
  filter: InsertFunctionFilter,
  recent: readonly NativeFunction[] = defaultRecentFunctions,
): readonly NativeFunction[] {
  const trimmed = query.trim().toLowerCase();
  if (trimmed) {
    const escaped = trimmed.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
    const wholeWord = /^\w(?:.*\w)?$/u.test(trimmed) ? new RegExp(`\\b${escaped}\\b`, 'i') : undefined;
    const tokens = trimmed.split(/\s+/u).filter(Boolean);
    const multiToken = tokens.length > 1;
    const tiers: NativeFunction[][] = [[], [], [], [], [], []];

    for (const name of sortedAllFunctions) {
      const lowerName = name.toLowerCase();
      const desc = catalog[name].description;
      const lowerDesc = desc.toLowerCase();
      if (lowerName === trimmed) {
        tiers[0]!.push(name);
      } else if (lowerName.startsWith(trimmed)) {
        tiers[1]!.push(name);
      } else if (lowerName.includes(trimmed)) {
        tiers[2]!.push(name);
      } else if (wholeWord && wholeWord.test(desc)) {
        tiers[3]!.push(name);
      } else if (lowerDesc.includes(trimmed)) {
        tiers[4]!.push(name);
      } else if (multiToken) {
        const haystack = `${lowerName} ${lowerDesc} ${functionCategory(name).toLowerCase()}`;
        if (tokens.every(token => haystack.includes(token))) {
          tiers[5]!.push(name);
        }
      }
    }
    return tiers.flat();
  }
  if (filter === 'Most Recently Used') return sanitizeRecentFunctions(recent);
  if (filter === 'All') return sortedAllFunctions;
  return functionsByCategory[filter];
}

export interface FunctionArgumentSpec {
  readonly name: string;
  readonly required: boolean;
}

export function initialFunctionArguments(name: NativeFunction): readonly FunctionArgumentSpec[] {
  const sig = functionSignature(name);
  if (!sig) return [];
  return sig[0].map(raw => {
    const required = !(raw.startsWith('[') && raw.endsWith(']'));
    return { name: required ? raw : raw.slice(1, -1), required };
  });
}

export function isVariadicFunction(name: NativeFunction): boolean {
  return Boolean(functionSignature(name)?.[1]);
}

function incrementTrailingNumber(label: string, fallbackIndex: number): string {
  const match = /^(.*?)(\d+)$/u.exec(label);
  if (match) return `${match[1]}${Number(match[2]) + 1}`;
  return `${label}${fallbackIndex}`;
}

export function nextVariadicArgument(
  name: NativeFunction,
  current: readonly FunctionArgumentSpec[],
): FunctionArgumentSpec | undefined {
  if (!isVariadicFunction(name) || current.length >= 30 || current.length === 0) return undefined;
  const last = current[current.length - 1]!;
  const prev = current[current.length - 2];
  const lastMatch = /^(.*?)(\d+)$/u.exec(last.name);
  const prevMatch = prev ? /^(.*?)(\d+)$/u.exec(prev.name) : null;
  if (lastMatch && prevMatch && lastMatch[2] === prevMatch[2] && lastMatch[1] !== prevMatch[1]) {
    // Paired variadic parameters (e.g. criteria_range1, criteria1 -> criteria_range2, criteria2).
    const nextNum = Number(lastMatch[2]) + 1;
    return { name: `${prevMatch[1]}${nextNum}`, required: false };
  }
  const ante = current[current.length - 3];
  const anteMatch = ante ? /^(.*?)(\d+)$/u.exec(ante.name) : null;
  if (prevMatch && anteMatch && prevMatch[1] !== anteMatch[1] && Number(prevMatch[2]) === Number(anteMatch[2])) {
    // Second item of a newly started pair -> match the prefix of prev and index of last.
    return { name: `${prevMatch[1]}${lastMatch ? lastMatch[2] : prevMatch[2]}`, required: false };
  }
  return { name: incrementTrailingNumber(last.name, current.length + 1), required: false };
}

export function buildFunctionFormula(
  name: NativeFunction,
  values: readonly string[],
  separator: ',' | ';',
): string {
  let end = values.length;
  while (end > 0 && values[end - 1]!.trim() === '') end--;
  const args = values.slice(0, end).map(value => value.trim());
  return `=${name}(${args.join(separator)})`;
}

export function formatArgumentReference(refersToText: string, activeSheetName: string): string {
  const withoutEq = refersToText.startsWith('=') ? refersToText.slice(1) : refersToText;
  const bang = withoutEq.lastIndexOf('!');
  if (bang <= 0) return withoutEq.replaceAll('$', '');
  const rawSheet = withoutEq.slice(0, bang);
  const relativeRef = withoutEq.slice(bang + 1).replaceAll('$', '');
  const unquoted = rawSheet.startsWith("'") && rawSheet.endsWith("'")
    ? rawSheet.slice(1, -1).replaceAll("''", "'")
    : rawSheet;
  return unquoted.toLowerCase() === activeSheetName.toLowerCase()
    ? relativeRef
    : `${rawSheet}!${relativeRef}`;
}
