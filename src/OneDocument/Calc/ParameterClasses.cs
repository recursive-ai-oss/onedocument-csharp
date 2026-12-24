using System;
using System.Collections.Frozen;
using System.Collections.Generic;
using System.Linq;

namespace RecursiveAI.OneDocument.Calc;

// What each parameter of a function asks for. The grammar of [MS-XLS] §2.5.198.17 only says whether a parameter takes a reference, so the
// class per parameter below is the one Excel 16.0.20625 writes in its own files. An array context starts at a parameter that works on whole
// arrays and lasts below it; in it, what would be a value is an array, and a range is not cut to the formula's row or column. The binary
// formula writers take the token classes from it and the evaluator the implicit intersection.
internal static class ParameterClasses
{
    // One letter per parameter; the last one repeats, or the letters after a bar do.
    //   v  a value
    //   w  a value that an array formula takes element by element
    //   b  a reference or a value; in an array formula, what is computed here is an array
    //   n  a reference or a value, never an array (the former add-in functions)
    //   e  a reference or an array: what is computed here is an array in any formula
    //   a  an array, also for a reference
    private const string Table =
        "ABS=v ACCRINT=n ACCRINTM=n ACOS=v ACOSH=v ADDRESS=v AGGREGATE=vven AMORDEGRC=n AMORLINC=n AND=b AREAS=b ASC=v ASIN=v ASINH=v ATAN=v ATAN2=v ATANH=v " +
        "AVEDEV=b AVERAGE=b AVERAGEA=b AVERAGEIF=bvb BAHTTEXT=v BESSELI=n BESSELJ=n BESSELK=n BESSELY=n BETADIST=v BETAINV=v BIN2DEC=n BIN2HEX=n BIN2OCT=n " +
        "BINOMDIST=v CEILING=v CEILING.MATH=v CELL=vb CHAR=v CHIDIST=v CHIINV=v CHITEST=a CHOOSE=wb CLEAN=v CODE=v COLUMN=b COLUMNS=e COMBIN=v COMPLEX=n " +
        "CONCAT=b CONCATENATE=v CONFIDENCE=v CORREL=a COS=v COSH=v COUNT=b COUNTA=b COUNTBLANK=b COUNTIF=bv COUPDAYBS=n COUPDAYS=n COUPDAYSNC=n COUPNCD=n " +
        "COUPNUM=n COUPPCD=n COVAR=a COVARIANCE.S=a CRITBINOM=v CUMIPMT=n CUMPRINC=n DATE=v DATEDIF=v DATESTRING=v DATEVALUE=v DAVERAGE=bn DAY=v DAYS=v " +
        "DAYS360=v DB=v DBCS=v DCOUNT=bn DCOUNTA=bn DDB=v DEC2BIN=n DEC2HEX=n DEC2OCT=n DEGREES=v DELTA=n DEVSQ=b DGET=bn DISC=n DMAX=bn DMIN=bn DOLLAR=v " +
        "DOLLARDE=n DOLLARFR=n DPRODUCT=bn DSTDEV=bn DSTDEVP=bn DSUM=bn DURATION=n DVAR=bn DVARP=bn EDATE=n EFFECT=n EOMONTH=n ERF=n ERFC=n ERROR.TYPE=v " +
        "EVEN=v EXACT=v EXP=v EXPONDIST=v FACT=v FACTDOUBLE=n FDIST=v FILTER=eew FIND=v FINDB=v FINV=v FISHER=v FISHERINV=v FIXED=v FLOOR=v FLOOR.PRECISE=v " +
        "FORECAST=va FORECAST.LINEAR=va FORMULATEXT=b FREQUENCY=e FTEST=a FV=v FVSCHEDULE=nb GAMMADIST=v GAMMAINV=v GAMMALN=v GCD=b GEOMEAN=b GESTEP=n " +
        "GETPIVOTDATA=nbv GROUPBY=bab GROWTH=eeen HARMEAN=b HEX2BIN=n HEX2DEC=n HEX2OCT=n HLOOKUP=vbbv HOUR=v HYPERLINK=vw HYPGEOMDIST=v IF=wb IFERROR=wb IFNA=wb IMABS=n " +
        "IMAGINARY=n IMARGUMENT=n IMCONJUGATE=n IMCOS=n IMDIV=n IMEXP=n IMLN=n IMLOG10=n IMLOG2=n IMPOWER=n IMPRODUCT=b IMREAL=n IMSIN=n IMSQRT=n IMSUB=n " +
        "IMSUM=b INDEX=ev INDIRECT=v INFO=v INT=v INTERCEPT=a INTRATE=n IPMT=v IRR=ev ISBLANK=v ISERR=v ISERROR=v ISEVEN=n ISFORMULA=b ISLOGICAL=v ISNA=v " +
        "ISNONTEXT=v ISNUMBER=v ISODD=n ISOWEEKNUM=v ISPMT=v ISREF=b ISTEXT=v ISTHAIDIGIT=v KURT=b LARGE=bv LCM=b LEFT=v LEFTB=v LEN=v LENB=v LINEST=een LN=v " +
        "LOG=v LOG10=v LOGEST=een LOGINV=v LOGNORMDIST=v LOOKUP=ve LOWER=v MATCH=vb MAX=b MAXA=b MDETERM=a MDURATION=n MEDIAN=b MID=v MIDB=v MIN=b MINA=b " +
        "MINUTE=v MINVERSE=a MIRR=ev MMULT=a MOD=v MODE=a MODE.SNGL=a MONTH=v MROUND=n MULTINOMIAL=b N=n NEGBINOMDIST=v NETWORKDAYS=nnb NETWORKDAYS.INTL=nnvb " +
        "NOMINAL=n NORM.DIST=v NORMDIST=v NORMINV=v NORMSDIST=v NORMSINV=v NOT=v NPER=v NPV=vb NUMBERSTRING=v NUMBERVALUE=v OCT2BIN=n OCT2DEC=n OCT2HEX=n " +
        "ODD=v ODDFPRICE=n ODDFYIELD=n ODDLPRICE=n ODDLYIELD=n OFFSET=bv OR=b PEARSON=a PERCENTILE=bv PERCENTILE.INC=bv PERCENTRANK=bv PERMUT=v PHONETIC=b " +
        "PMT=v POISSON=v POWER=v PPMT=v PRICE=n PRICEDISC=n PRICEMAT=n PROB=aav PRODUCT=b PROPER=v PV=v QUARTILE=bv QUARTILE.EXC=bv QUOTIENT=n RADIANS=v " +
        "RANDBETWEEN=n RANK=vbv RANK.EQ=vbv RATE=v RECEIVED=n REPLACE=v REPLACEB=v REPT=v RIGHT=v RIGHTB=v ROMAN=v ROUND=v ROUNDBAHTDOWN=v ROUNDBAHTUP=v " +
        "ROUNDDOWN=v ROUNDUP=v ROW=b ROWS=e RSQ=a SEARCH=v SEARCHB=v SECOND=v SEQUENCE=v SERIESSUM=nnnb SHEET=b SHEETS=b SIGN=v SIN=v SINH=v SKEW=b SLN=v " +
        "SLOPE=a SMALL=bv SORT=aaav SQRT=v SQRTPI=n STANDARDIZE=v STDEV=b STDEV.P=b STDEV.S=b STDEVA=b STDEVP=b STDEVPA=b STEYX=a SUBSTITUTE=v SUBTOTAL=vb " +
        "SUM=b SUMIF=bvb SUMPRODUCT=a SUMSQ=b SUMX2MY2=a SUMX2PY2=a SUMXMY2=a SYD=v T=n TAN=v TANH=v TBILLEQ=n TBILLPRICE=n TBILLYIELD=n TDIST=v TEXT=v " +
        "TEXTJOIN=bvb THAIDAYOFWEEK=v THAIDIGIT=v THAIMONTHOFYEAR=v THAINUMSOUND=v THAINUMSTRING=v THAISTRINGLENGTH=v THAIYEAR=v TIME=v TIMEVALUE=v TINV=v " +
        "TRANSPOSE=w TREND=eeen TRIM=v TRIMMEAN=bv TRUNC=v TTEST=aav TYPE=w UNICHAR=v UNIQUE=av UPPER=v USDOLLAR=v VALUE=v VAR=b VAR.S=b VARA=b VARP=b VARPA=b " +
        "VDB=v VLOOKUP=vbbv WEEKDAY=v WEEKNUM=n WEIBULL=v WORKDAY=nnb WORKDAY.INTL=nnvb XIRR=bbn XLOOKUP=veebv XMATCH=vev XNPV=nb XOR=b YEAR=v YEARFRAC=n " +
        "YIELD=n YIELDDISC=n YIELDMAT=n ZTEST=bv AVERAGEIFS=b|bv COUNTIFS=|bv IFS=|wb MAXIFS=b|bv MINIFS=b|bv SORTBY=a|av SUMIFS=b|bv SWITCH=w|wb ";

    private static readonly FrozenDictionary<string, string> Parameters = Table.Split(' ', StringSplitOptions.RemoveEmptyEntries)
        .Select(static e => e.Split('=')).ToFrozenDictionary(static p => p[0], static p => p[1], StringComparer.OrdinalIgnoreCase);

    // Parameters that take one value even below a parameter that works on whole arrays: entered as Range.Formula in such a place, Excel
    // 16.0.20625 shows @ there in Formula2. A bit per parameter from the first; -1 is every parameter, -2 every one but the first.
    private static readonly FrozenDictionary<string, int> SingleValued = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
    {
        ["AGGREGATE"] = 8, ["CELL"] = 1, ["DAVERAGE"] = -2, ["DCOUNT"] = -2, ["DCOUNTA"] = -2, ["DDB"] = 8, ["DGET"] = -2, ["DMAX"] = -2, ["DMIN"] = -2,
        ["DPRODUCT"] = -2, ["DSTDEV"] = -2, ["DSTDEVP"] = -2, ["DSUM"] = -2, ["DVAR"] = -2, ["DVARP"] = -2, ["CHOOSE"] = -1, ["CHOOSECOLS"] = -2, ["CHOOSEROWS"] = -2, ["DROP"] = -2, ["EXPAND"] = -2, ["FILTER"] = 4, ["GROWTH"] = 8,
        ["HLOOKUP"] = -1, ["HYPERLINK"] = -1, ["IF"] = -1, ["IFERROR"] = -1, ["IFNA"] = -1, ["IFS"] = -1, ["INDEX"] = -2, ["INDIRECT"] = -1,
        ["LINEST"] = 12, ["LOGEST"] = 12, ["MATCH"] = 4, ["MUNIT"] = -1, ["OFFSET"] = -2, ["SEQUENCE"] = -1, ["SORT"] = -2, ["SORTBY"] = 0b0101_0100,
        ["SWITCH"] = -1, ["TAKE"] = -2, ["TEXTSPLIT"] = -1, ["TREND"] = 8, ["UNIQUE"] = -2, ["VLOOKUP"] = -1, ["WRAPCOLS"] = -2, ["WRAPROWS"] = -2,
        ["XLOOKUP"] = 0b11_1001,
    }.ToFrozenDictionary(StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether an argument is one value wherever the call stands, so that what is computed there is cut to the formula's row or column.</summary>
    public static bool TakesOneValue(string function, int index) =>
        SingleValued.TryGetValue(function, out int parameters)
        && (parameters == -1 || (parameters == -2 ? index > 0 : index < 31 && (parameters & (1 << index)) != 0));

    /// <summary>The letter of one argument of a call. A function the table does not know takes a reference or a value.</summary>
    public static char Of(string function, int index, int count)
    {
        char kind = 'b';
        if (Parameters.TryGetValue(function, out string? spec))
        {
            int bar = spec.IndexOf('|', StringComparison.Ordinal);
            kind = bar < 0 ? spec[Math.Min(index, spec.Length - 1)]
                : index < bar ? spec[index] : spec[bar + 1 + ((index - bar) % (spec.Length - bar - 1))];

            // A last argument without a pair is the default of SWITCH: a result, not a case.
            if (function.Equals("SWITCH", StringComparison.OrdinalIgnoreCase) && index == count - 1 && index % 2 == 1)
            {
                kind = 'b';
            }
        }

        return kind;
    }
}
