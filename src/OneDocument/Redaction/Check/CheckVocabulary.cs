namespace RecursiveAI.OneDocument.Redaction.Check;

// What the check knows to be harmless. Everything here is a list of what cannot show text in a way the search would miss; a name that is
// not listed, where it could put text next to text or make text out of pieces, is reported instead of being assumed away.
internal static class CheckVocabulary
{
    public const string Wml = "w";
    public const string Dml = "a";
    public const string Sml = "x";
    public const string Math = "m";
    public const string Mc = "mc";
    public const string Pml = "p";
    public const string Chart = "c";
    public const string Vml = "v";
    public const string Svg = "svg";

    private const string Ooxml = "http://schemas.openxmlformats.org/";
    private const string Strict = "http://purl.oclc.org/ooxml/";
    private const string Ms = "http://schemas.microsoft.com/";

    private static HashSet<string> Set(string words) => new(words.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries), StringComparer.Ordinal);

    // Namespaces whose markup is understood well enough that text in it is where the walk looks for it. A short name stands for the
    // ones with rules of their own.
    private static readonly Dictionary<string, string> Known = Namespaces();

    private static Dictionary<string, string> Namespaces()
    {
        var known = new Dictionary<string, string>(StringComparer.Ordinal);
        void Add(string kind, params string[] uris)
        {
            foreach (string uri in uris)
            {
                known[uri] = kind;
            }
        }

        Add(Wml, Ooxml + "wordprocessingml/2006/main", Strict + "wordprocessingml/main");
        Add(Dml, Ooxml + "drawingml/2006/main", Strict + "drawingml/main");
        Add(Sml, Ooxml + "spreadsheetml/2006/main", Strict + "spreadsheetml/main");
        Add(Math, Ooxml + "officeDocument/2006/math", Strict + "officeDocument/math");
        Add(Mc, Ooxml + "markup-compatibility/2006");
        Add(Pml, Ooxml + "presentationml/2006/main", Strict + "presentationml/main");
        Add(Chart, Ooxml + "drawingml/2006/chart", Strict + "drawingml/chart");
        Add(Vml, "urn:schemas-microsoft-com:vml");
        Add(Svg, "http://www.w3.org/2000/svg");
        Add("other", "http://schemas.libreoffice.org/");

        foreach (string name in Set("relationships wordprocessingDrawing spreadsheetDrawing chartDrawing diagram picture chartDrawing compatibility lockedCanvas table"))
        {
            Add("other", Ooxml + "drawingml/2006/" + name, Strict + "drawingml/" + name);
        }

        foreach (string name in Set("relationships extended-properties custom-properties docPropsVTypes bibliography customXml characteristics sharedTypes"))
        {
            Add("other", Ooxml + "officeDocument/2006/" + name, Strict + "officeDocument/" + name);
        }

        Add("other", Strict + "officeDocument/extendedProperties", Strict + "officeDocument/customProperties");
        Add("other", Ooxml + "schemaLibrary/2006/main", Strict + "schemaLibrary/main");
        Add("other", Ooxml + "package/2006/relationships", Ooxml + "package/2006/content-types", Ooxml + "package/2006/metadata/core-properties",
            Ooxml + "package/2006/digital-signature", "http://purl.org/dc/elements/1.1/", "http://purl.org/dc/terms/", "http://purl.org/dc/dcmitype/",
            "http://www.w3.org/2001/XMLSchema-instance", "http://www.w3.org/XML/1998/namespace", "http://www.w3.org/1999/xlink",
            "http://www.w3.org/2001/XMLSchema", "urn:schemas-microsoft-com:office:office", "urn:schemas-microsoft-com:office:word",
            "urn:schemas-microsoft-com:office:excel", "urn:schemas-microsoft-com:office:powerpoint");

        foreach (string name in Set("2010/wordml 2012/wordml 2015/wordml/symex 2016/wordml/cid 2018/wordml 2018/wordml/cex 2020/wordml/sdtdatahash 2023/wordml/word16du 2024/wordml/sdtformatlock 2006/wordml"))
        {
            Add("w-ext", Ms + "office/word/" + name);
        }

        Add("w-ext", Ms + "office/word/2010/wordprocessingDrawing", Ms + "office/word/2010/wordprocessingCanvas", Ms + "office/word/2010/wordprocessingGroup",
            Ms + "office/word/2010/wordprocessingShape", Ms + "office/word/2010/wordprocessingInk", Ms + "office/word/2012/wordprocessingDrawing");

        foreach (string name in Set("2009/9/main 2009/9/ac 2010/11/main 2010/11/ac 2011/1/ac 2006/main 2014/revision 2014/11/main 2015/9/ac 2016/9/main"))
        {
            Add("x-ext", Ms + "office/spreadsheetml/" + name);
        }

        foreach (string name in Set("revision revision2 revision3 revision5 revision6 revision9 revision10 pivotlayout"))
        {
            Add("x-ext", Ms + "office/spreadsheetml/2014/" + name, Ms + "office/spreadsheetml/2015/" + name, Ms + "office/spreadsheetml/2016/" + name);
        }

        Add("x-ext", Ms + "office/excel/2006/main", Ms + "office/excel/2010/spreadsheetDrawing",
            Ms + "office/spreadsheetml/2017/richdata", Ms + "office/spreadsheetml/2017/richdata2", Ms + "office/spreadsheetml/2018/threadedcomments",
            Ms + "office/spreadsheetml/2018/calcfeatures", Ms + "office/spreadsheetml/2018/08/main", Ms + "office/spreadsheetml/2019/extlinksprops",
            Ms + "office/spreadsheetml/2020/pivotNov2020", Ms + "office/spreadsheetml/2022/pivotRichData");

        foreach (string name in Set("2010/main 2012/main 2013/main/command 2015/main 2015/10/main 2015/09/main 2016/11/main 2016/slidezoom 2016/sectionzoom 2016/summaryzoom 2018/8/main 2018/4/main 2020/02/main 2021/06/main 2022/03/main 2022/08/main 2023/02/main 2017/3/main"))
        {
            Add("p-ext", Ms + "office/powerpoint/" + name);
        }

        foreach (string name in Set("2010/main 2012/main 2013/main/command 2014/main 2016/11/main 2017/decorative 2018/hyperlinkcolor 2016/SVG/main 2016/ink 2017/model3d 2014/chartex 2015/10/21/chart 2014/chart 2012/chart 2007/8/2/chart 2016/5/9/chart 2012/chartStyle 2007/8/2/chart/diagram 2008/diagram 2010/diagram 2018/animation 2018/animation/model3d 2020/classificationShape 2018/sketchyshapes 2021/scriptlink"))
        {
            Add("draw-ext", Ms + "office/drawing/" + name);
        }

        Add("draw-ext", Ms + "office/drawing/2008/diagram", Ms + "office/drawing/2014/chart/ac");
        Add("other", Ms + "office/thememl/2012/main", Ms + "office/2006/metadata/properties", Ms + "office/infopath/2007/PartnerControls",
            Ms + "office/2006/metadata/contentType", Ms + "office/2006/metadata/properties/metaAttributes", Ms + "office/2006/documentManagement/types",
            Ms + "sharepoint/v3/contenttype/forms", Ms + "office/webextensions/webextension/2010/11", Ms + "office/webextensions/taskpanes/2010/11",
            Ms + "office/2020/mipLabelMetadata", Ms + "office/2006/coverPageProps", Ms + "office/2006/customDocumentInformationPanel",
            Ms + "office/2009/07/customui", Ms + "office/2006/01/customui", "http://www.w3.org/2003/InkML", Ms + "ink/2010/main",
            Ms + "office/powerpoint/2015/main", "http://www.wps.cn/officeDocument/2013/wpsCustomData");
        return known;
    }

    /// <summary>The family of a namespace: one of the short names, another known one, or null when it is not known.</summary>
    public static string? Family(string ns) => ns.Length == 0 ? "none" : Known.GetValueOrDefault(ns);

    // Word: what may stand in a paragraph beside runs, and in a wrapper inside a paragraph.
    public static readonly HashSet<string> WordInline = Set("""
        pPr r hyperlink ins del moveFrom moveTo smartTag customXml sdt sdtContent fldSimple dir bdo subDoc
        bookmarkStart bookmarkEnd commentRangeStart commentRangeEnd permStart permEnd proofErr
        moveFromRangeStart moveFromRangeEnd moveToRangeStart moveToRangeEnd
        customXmlInsRangeStart customXmlInsRangeEnd customXmlDelRangeStart customXmlDelRangeEnd
        customXmlMoveFromRangeStart customXmlMoveFromRangeEnd customXmlMoveToRangeStart customXmlMoveToRangeEnd
        sdtPr sdtEndPr smartTagPr customXmlPr
        """);

    // Word: what may stand in a run.
    public static readonly HashSet<string> WordRun = Set("""
        rPr t delText instrText delInstrText tab br cr noBreakHyphen softHyphen sym ptab fldChar drawing pict object
        footnoteReference endnoteReference commentReference footnoteRef endnoteRef annotationRef separator continuationSeparator
        lastRenderedPageBreak pgNum dayShort monthShort yearShort dayLong monthLong yearLong ruby contentPart
        """);

    // Word run properties that change nothing about whether or what text is shown.
    public static readonly HashSet<string> WordCertainProperties = Set("""
        rFonts b bCs i iCs color sz szCs u lang kern spacing w position noProof vertAlign strike dstrike highlight shd bdr outline shadow
        emboss imprint effect em eastAsianLayout fitText rtl cs snapToGrid caps smallCaps rStyle noBreakHyphen oMath
        ligatures numForm numSpacing stylisticSets cntxtAlts
        """);

    // Word run properties that are known, but may hide the text or belong to one way of reading it.
    public static readonly HashSet<string> WordOtherProperties = Set("""
        vanish specVanish webHidden rPrChange ins del moveFrom moveTo glow reflection textOutline textFill scene3d props3d
        """);

    public static readonly HashSet<string> WordParagraphProperties = Set("""
        pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku
        wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing
        mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange collapsed
        """);

    public static readonly HashSet<string> WordCertainWrappers = Set("sdt sdtContent hyperlink smartTag customXml dir bdo fldSimple");

    // Field types that only show what they keep as their result.
    public static readonly HashSet<string> ResultFields = Set("""
        PAGE NUMPAGES SECTION SECTIONPAGES DATE TIME CREATEDATE SAVEDATE PRINTDATE EDITTIME AUTHOR TITLE SUBJECT KEYWORDS COMMENTS FILENAME
        FILESIZE NUMWORDS NUMCHARS DOCPROPERTY DOCVARIABLE HYPERLINK REF PAGEREF NOTEREF FTNREF SEQ STYLEREF TOC TOA TA TC XE RD INDEX
        MERGEFIELD MERGEREC MERGESEQ IF = SET ASK FILLIN INCLUDETEXT INCLUDEPICTURE LINK CITATION BIBLIOGRAPHY ADDRESSBLOCK GREETINGLINE
        NEXT NEXTIF SKIPIF COMPARE FORMTEXT FORMCHECKBOX FORMDROPDOWN USERNAME USERINITIALS USERADDRESS LASTSAVEDBY TEMPLATE REVNUM INFO
        AUTOTEXTLIST LISTNUM SHAPE EMBED PRIVATE ADDIN DATA GLOSSARY DDE DDEAUTO IMPORT
        """);

    // ECMA-376 Part 1 17.18.59: number formats that write only characters of scripts other than Latin.
    public static readonly HashSet<string> OtherScriptNumbers = Set("""
        aiueo aiueoFullWidth arabicAbjad arabicAlpha chineseCounting chineseCountingThousand chineseLegalSimplified chosung
        decimalEnclosedCircle decimalEnclosedCircleChinese decimalEnclosedFullstop decimalEnclosedParen decimalFullWidth decimalFullWidth2
        ganada hebrew1 hebrew2 hindiConsonants hindiCounting hindiNumbers hindiVowels ideographDigital ideographEnclosedCircle
        ideographLegalTraditional ideographTraditional ideographZodiac ideographZodiacTraditional iroha irohaFullWidth japaneseCounting
        japaneseDigitalTenThousand japaneseLegal koreanCounting koreanDigital koreanDigital2 koreanLegal russianLower russianUpper
        taiwaneseCounting taiwaneseCountingThousand taiwaneseDigital thaiCounting thaiLetters thaiNumbers
        """);

    // Math: elements whose content is read in order. Characters they add are in attributes, which the walk turns into pieces.
    public static readonly HashSet<string> MathElements = Set("""
        oMathPara oMathParaPr oMath r rPr t acc accPr bar barPr box boxPr borderBox borderBoxPr d dPr eqArr eqArrPr f fPr func funcPr fName
        groupChr groupChrPr limLow limLowPr limUpp limUppPr m mPr mr nary naryPr phant phantPr rad radPr deg sPre sPrePr sSub sSubPr
        sSubSup sSubSupPr sSup sSupPr e num den lim sub sup ctrlPr argPr
        """);

    // DrawingML text.
    public static readonly HashSet<string> DrawingParagraph = Set("pPr r br fld endParaRPr");

    public static readonly HashSet<string> DrawingRun = Set("rPr pPr t");

    public static readonly HashSet<string> DrawingRunAttributes = Set("""
        kumimoji lang altLang sz b i u strike kern cap spc normalizeH baseline noProof dirty err smtClean smtId bmk
        """);

    public static readonly HashSet<string> DrawingRunChildren = Set("""
        ln noFill solidFill gradFill blipFill pattFill grpFill effectLst effectDag highlight uLnTx uLn uFillTx uFill latin ea cs sym
        hlinkClick hlinkMouseOver rtl extLst
        """);

    public static readonly HashSet<string> DrawingParagraphChildren = Set("""
        lnSpc spcBef spcAft buClrTx buClr buSzTx buSzPct buSzPts buFontTx buFont buNone buAutoNum buChar buBlip tabLst defRPr extLst
        """);

    // SpreadsheetML rich text.
    public static readonly HashSet<string> SheetString = Set("r t rPh phoneticPr");

    public static readonly HashSet<string> SheetRun = Set("rPr t");

    public static readonly HashSet<string> SheetRunProperties = Set("""
        rFont charset family b i strike outline shadow condense extend color sz u vertAlign scheme
        """);

    public static readonly HashSet<string> SheetCell = Set("f v is extLst");

    public static readonly HashSet<string> SheetCellTypes = Set("b d e inlineStr n s str");

    // Word numbering level.
    public static readonly HashSet<string> WordLevel = Set("""
        start numFmt lvlRestart pStyle isLgl suff lvlText lvlPicBulletId legacy lvlJc pPr rPr
        """);

    public static readonly HashSet<string> NumberFunctions = Set("""
        SUM AVERAGE COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS SUMIF SUMIFS SUMPRODUCT AVERAGEIF AVERAGEIFS MIN MAX MINIFS MAXIFS ROUND ROUNDUP
        ROUNDDOWN INT ABS LEN MOD POWER SQRT PRODUCT SUBTOTAL AGGREGATE CEILING FLOOR TRUNC SIGN EXP LN LOG LOG10 PI ROW COLUMN ROWS COLUMNS
        AND OR NOT ISBLANK ISNUMBER ISTEXT ISERROR ISNA DATE TIME YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY TODAY NOW EDATE EOMONTH DAYS
        NETWORKDAYS WORKDAY RAND RANDBETWEEN MEDIAN STDEV VAR RANK LARGE SMALL PMT PV FV NPV IRR RATE NPER
        """);

    public static readonly HashSet<string> HarmlessCss = Set("""
        fill fill-opacity fill-rule stroke stroke-width stroke-linecap stroke-linejoin stroke-miterlimit stroke-dasharray stroke-dashoffset
        stroke-opacity opacity font font-family font-size font-weight font-style stop-color stop-opacity clip-rule clip-path mask filter
        shape-rendering text-rendering text-anchor dominant-baseline color overflow enable-background mix-blend-mode isolation paint-order
        vector-effect marker marker-start marker-mid marker-end line-height white-space display visibility text-transform font-variant
        """);

    public static readonly HashSet<string> SvgElements = Set("""
        svg g path rect circle ellipse line polyline polygon text tspan textPath defs clipPath mask linearGradient radialGradient stop
        pattern image use symbol marker title desc metadata style switch a filter feBlend feColorMatrix feComponentTransfer feComposite
        feFlood feGaussianBlur feMerge feMergeNode feOffset feFuncA feFuncR feFuncG feFuncB feImage feMorphology feTile feTurbulence
        feConvolveMatrix feDiffuseLighting feSpecularLighting feDisplacementMap feDropShadow fePointLight feSpotLight feDistantLight
        """);

    // Cell, column and row references and lists of them, as ECMA-376 Part 1 18.18.62 writes them.
    public static bool IsAddress(string value)
    {
        foreach (string one in value.Split([' ', ':'], StringSplitOptions.RemoveEmptyEntries))
        {
            ReadOnlySpan<char> rest = one.AsSpan().TrimStart('$');
            int letters = 0;
            while (letters < rest.Length && letters < 4 && char.IsAsciiLetterUpper(rest[letters]))
            {
                letters++;
            }

            rest = rest[letters..].TrimStart('$');
            if (letters > 3 || rest.Length > 7 || rest.ContainsAnyExceptInRange('0', '9'))
            {
                return false;
            }
        }

        return true;
    }

    // Elements whose text is a formula (ECMA-376 Part 1 18.3.1, 18.2.5, 18.5.1, 21.2.2.71). Of its text, only what it quotes is content.
    public static bool IsFormula(string name) => name is "f" or "formula" or "formula1" or "formula2" or "definedName" or "calculatedColumnFormula" or "totalsRowFormula";

    // The strings a formula holds, without its references, numbers and names.
    public static IEnumerable<string> Quoted(string formula)
    {
        var value = new System.Text.StringBuilder();
        for (int i = 0; i < formula.Length; i++)
        {
            // A quoted sheet name may hold a quotation mark of its own.
            if (formula[i] == '\'')
            {
                int end = formula.IndexOf('\'', i + 1);
                i = end < 0 ? formula.Length : end;
            }
            else if (formula[i] == '"')
            {
                value.Clear();
                for (i++; i < formula.Length; i++)
                {
                    if (formula[i] == '"')
                    {
                        if (i + 1 >= formula.Length || formula[i + 1] != '"')
                        {
                            break;
                        }

                        i++;
                    }

                    value.Append(formula[i]);
                }

                yield return value.ToString();
            }
        }
    }

    // Text elements that hold numbers about the file or a position, never content.
    public static bool IsBookkeeping(string ns, string name) =>
        name is "posOffset" or "pctWidth" or "pctHeight" or "pctPosHOffset" or "pctPosVOffset" or "colOff" or "rowOff" or "col" or "row"
        || (ns.EndsWith("extended-properties", StringComparison.Ordinal) || ns.EndsWith("extendedProperties", StringComparison.Ordinal))
            && name is "Pages" or "Words" or "Characters" or "CharactersWithSpaces" or "Lines" or "Paragraphs" or "Slides" or "Notes" or "HiddenSlides"
                or "MMClips" or "TotalTime" or "AppVersion" or "DocSecurity" or "ScaleCrop" or "LinksUpToDate" or "SharedDoc" or "HyperlinksChanged";

    // The names the formats' own producers give parts and folders (ECMA-376 Part 1 11-15). A path made only of these, with numbers,
    // says what kind of part it is and nothing a person wrote.
    private static readonly HashSet<string> PartWords = Set("""
        _rels docProps customXml word xl ppt media theme embeddings fonts glossary charts diagrams drawings worksheets chartsheets tables
        slides slideLayouts slideMasters notesSlides notesMasters handoutMasters comments pivotTables pivotCache externalLinks printerSettings
        document styles stylesWithEffects settings webSettings fontTable numbering footnotes endnotes header footer comments commentsExtended
        commentsIds commentsExtensible people app core custom item itemProps workbook sheet sharedStrings calcChain metadata connections table
        drawing vmlDrawing chart style colors data layout quickStyle presentation presProps viewProps tableStyles slide slideLayout slideMaster
        notesSlide notesMaster handoutMaster commentAuthors authors image oleObject package thumbnail vbaProject threadedComment person
        pivotTable pivotCacheDefinition pivotCacheRecords externalLink printerSettings font [Content_Types]
        """);

    private static readonly HashSet<string> PartExtensions = Set("xml rels bin png jpg jpeg gif emf wmf vml odttf tif tiff bmp svg");

    public static bool IsConventionalPath(string path)
    {
        foreach (string piece in path.Split('/'))
        {
            if (piece is "" or "." or "..")
            {
                continue;
            }

            string stem = piece;
            for (int dot = stem.LastIndexOf('.'); dot >= 0 && PartExtensions.Contains(stem[(dot + 1)..]); dot = stem.LastIndexOf('.'))
            {
                stem = stem[..dot];
            }

            if (stem.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9') is { Length: > 0 } word && !PartWords.Contains(word) && !PartWords.Contains(char.ToLowerInvariant(word[0]) + word[1..]))
            {
                return false;
            }
        }

        return true;
    }

    // Values that the formats themselves define, which a search for an ordinary word would otherwise find.
    public static bool IsDefinedValue(string element, string attribute, string value) => attribute switch
    {
        "Type" => element == "Relationship" && (value.StartsWith(Ooxml, StringComparison.Ordinal) || value.StartsWith(Strict, StringComparison.Ordinal) || value.StartsWith(Ms, StringComparison.Ordinal)),
        "ContentType" => (element is "Override" or "Default") && (value.StartsWith("application/vnd.openxmlformats", StringComparison.Ordinal) || value.StartsWith("application/vnd.ms-", StringComparison.Ordinal) || value is "application/xml"),
        "PartName" or "Extension" => (element is "Override" or "Default") && IsConventionalPath(value),
        "Target" => element == "Relationship" && IsConventionalPath(value),
        "Id" => element == "Relationship" && value.StartsWith("rId", StringComparison.Ordinal) && IsConventionalPath(value[3..]),
        "t" => element == "c" && SheetCellTypes.Contains(value),
        "strike" => value is "noStrike" or "sngStrike" or "dblStrike",
        "loTypeId" or "qsTypeId" or "csTypeId" or "uniqueId" => value.StartsWith("urn:microsoft.com/office/officeart/", StringComparison.Ordinal),
        _ => false,
    };

    private static readonly HashSet<string> MediaTypes = Set("""
        image/png image/jpeg image/jpg image/gif image/bmp image/tiff image/x-emf image/x-wmf image/emf image/wmf image/svg+xml image/x-icon
        image/vnd.ms-photo audio/mpeg audio/wav audio/x-wav audio/mp4 video/mp4 video/mpeg video/x-msvideo video/x-ms-wmv
        application/xml application/octet-stream application/inkml+xml
        """);

    // A content type or file extension that names a well-known kind of content.
    public static bool IsFormatKind(string attribute, string value) => attribute switch
    {
        "ContentType" => MediaTypes.Contains(value),
        "Extension" => PartExtensions.Contains(value.ToLowerInvariant()) || value.ToLowerInvariant() is "docx" or "xlsx" or "pptx" or "xlsm" or "xlsb" or "wdp" or "wav" or "mp3" or "mp4" or "psmdcp" or "sigs",
        _ => false,
    };

    // Attributes that carry text a person wrote.
    public static bool IsContentAttribute(string name) =>
        name is "descr" or "title" or "tooltip" or "display" or "name" or "v" or "string" or "Target" or "lastValue" or "prompt" or "error"
            or "promptTitle" or "errorTitle" or "author" or "userId" or "caption" or "label" or "text";
}
