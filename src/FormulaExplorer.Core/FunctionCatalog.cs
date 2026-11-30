using System;
using System.Collections.Generic;

namespace FormulaExplorer.Core
{
    public static class FunctionCatalog
    {
        // Deliberate allow-list: an unknown function may be a VBA/XLL UDF with hidden dependencies.
        public static readonly HashSet<string> SafeToEvaluate = new HashSet<string>((
            "ABS ACOS ASIN ATAN ATAN2 COS SIN TAN PI SQRT EXP LN LOG LOG10 POWER MOD QUOTIENT SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN MROUND CEILING FLOOR " +
            "SUM PRODUCT SUMPRODUCT AGGREGATE SUBTOTAL AVERAGE MIN MAX COUNT COUNTA COUNTBLANK MEDIAN STDEV STDEV.S STDEV.P VAR VAR.S VAR.P " +
            "IF IFS IFERROR IFNA AND OR NOT XOR TRUE FALSE CHOOSE SWITCH " +
            "SUMIF SUMIFS COUNTIF COUNTIFS AVERAGEIF AVERAGEIFS MINIFS MAXIFS " +
            "INDEX MATCH XMATCH VLOOKUP HLOOKUP XLOOKUP OFFSET INDIRECT ROW COLUMN ROWS COLUMNS " +
            "YEAR MONTH DAY DATE DATEVALUE TIME HOUR MINUTE SECOND DAYS DAYS360 EDATE EOMONTH NETWORKDAYS WORKDAY YEARFRAC " +
            "LEFT RIGHT MID LEN LOWER UPPER PROPER TRIM CLEAN CONCATENATE CONCAT TEXTJOIN SUBSTITUTE REPLACE FIND SEARCH EXACT VALUE TEXT " +
            "ISNUMBER ISTEXT ISBLANK ISERROR ISERR ISNA ISLOGICAL N T NA TYPE " +
            "NPV XNPV IRR XIRR MIRR PV FV PMT IPMT PPMT RATE NPER SLN DB DDB VDB " +
            "FILTER SORT SORTBY UNIQUE TRANSPOSE SEQUENCE TAKE DROP CHOOSECOLS CHOOSEROWS HSTACK VSTACK").Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase);
        public static bool HasKnownDependencies(string name) => SafeToEvaluate.Contains(name) || name == "TODAY" || name == "NOW" || name == "RAND" || name == "RANDBETWEEN" || name == "RANDARRAY";
    }
}
