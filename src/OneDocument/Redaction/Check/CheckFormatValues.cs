namespace RecursiveAI.OneDocument.Redaction.Check;

// Settings of layout and appearance, which hold numbers and fixed words and never text a reader sees: a search for "4419" is not
// answered by an indent of 4419 twips. An attribute counts only when the schema gives it no room for text (it is listed here, by
// element) and its whole value is one of that attribute's fixed words or has its numeric form. Everything else is searched.
internal static class CheckFormatValues
{
    // element attributes=kind ...: n a number or measure, b a truth value, h a hexadecimal colour or identifier, k a colour of any
    // spelling, r cell references, and a name for one of the lists of fixed words below. Left out on purpose: whatever the application
    // writes out for a reader (first page numbers, axis bounds, form field and list entries, dates).
    private const string Table = """
        ind left,right,start,end,hanging,firstLine,leftChars,rightChars,startChars,endChars,hangingChars,firstLineChars=n
        spacing before,after,line,beforeLines,afterLines,val=n lineRule=lineRule beforeAutospacing,afterAutospacing=b
        pgSz w,h,code=n orient=orient
        pgMar top,right,bottom,left,header,footer,gutter=n
        cols space,num=n equalWidth,sep=b
        col w,space,min,max,width,style,outlineLevel=n customWidth,bestFit,hidden,collapsed=b
        tab pos=n val=tab leader=leader
        tblW w=n type=widthType
        tcW w=n type=widthType
        tblInd w=n type=widthType
        tblCellSpacing w=n type=widthType
        wBefore w=n type=widthType
        wAfter w=n type=widthType
        top w,sz,space=n type=widthType color=h themeColor=theme val=border rgb=h theme,indexed=n
        left w,sz,space=n type=widthType color=h themeColor=theme val=border rgb=h theme,indexed=n
        bottom w,sz,space=n type=widthType color=h themeColor=theme val=border rgb=h theme,indexed=n
        right w,sz,space=n type=widthType color=h themeColor=theme val=border rgb=h theme,indexed=n
        start w,sz,space=n type=widthType color=h themeColor=theme val=border
        end w,sz,space=n type=widthType color=h themeColor=theme val=border
        insideH w,sz,space=n type=widthType color=h themeColor=theme val=border
        insideV w,sz,space=n type=widthType color=h themeColor=theme val=border
        between sz,space=n color=h themeColor=theme val=border
        bar sz,space=n color=h themeColor=theme val=border
        bdr sz,space=n color=h themeColor=theme val=border
        gridCol w=n
        gridSpan val=n
        gridBefore val=n
        gridAfter val=n
        trHeight val=n hRule=lineRule
        sz val=n
        szCs val=n
        kern val=n
        position val=n
        w val=n
        ilvl val=n
        numId val=n
        outlineLvl val=n
        jc val=align
        vAlign val=align
        vertAlign val=vertAlign
        textAlignment val=align
        textDirection val=direction
        u val=underline color=h themeColor=theme
        color val=h themeColor=theme themeTint,themeShade=h rgb=h theme,indexed,tint=n auto=b
        highlight val=highlight
        shd val=pattern color,fill=h themeColor,themeFill=theme themeFillShade,themeFillTint=h
        framePr w,h,x,y,hSpace,vSpace,lines=n hRule=lineRule vAnchor,hAnchor=anchor wrap=frameWrap
        docGrid linePitch,charSpace=n type=gridType
        tblLook val=h firstRow,lastRow,firstColumn,lastColumn,noHBand,noVBand=b
        cnfStyle val=n
        rsid val=h
        rsidRoot val=h
        p rsidR,rsidRPr,rsidRDefault,rsidP,rsidDel,paraId,textId=h
        r rsidR,rsidRPr,rsidDel=h
        tr rsidR,rsidRPr,rsidTr,rsidDel,paraId,textId=h h=n
        sectPr rsidR,rsidRPr,rsidSect,rsidDel=h
        commentId paraId,durableId=h
        commentEx paraId,paraIdParent=h done=b
        commentExtensible durableId=h
        off x,y=n
        ext cx,cy=n
        chOff x,y=n
        chExt cx,cy=n
        extent cx,cy=n
        effectExtent l,t,r,b=n
        inline distT,distB,distL,distR=n
        anchor distT,distB,distL,distR,relativeHeight=n simplePos,behindDoc,locked,layoutInCell,allowOverlap=b
        simplePos x,y=n
        positionH relativeFrom=relativeFrom
        positionV relativeFrom=relativeFrom
        xfrm rot=n flipH,flipV=b
        ln w=n cap=lineCap cmpd=compound algn=penAlign
        rPr sz,kern,spc,baseline,smtId=n b,i,dirty,err,smtClean,noProof=b u=underline strike=strike cap=textCap
        defRPr sz,kern,spc,baseline=n b,i=b u=underline strike=strike cap=textCap
        endParaRPr sz,kern,spc,baseline=n b,i,dirty=b u=underline strike=strike cap=textCap
        pPr marL,marR,indent,lvl,defTabSz=n algn=algn rtl=b fontAlgn=fontAlign
        bodyPr lIns,tIns,rIns,bIns,rot,numCol,spcCol=n anchor=algn anchorCtr,rtlCol,upright,compatLnSpc=b wrap=bodyWrap vert=vert
        srgbClr val=h
        schemeClr val=theme
        lumMod val=n
        lumOff val=n
        alpha val=n
        tint val=n
        shade val=n
        satMod val=n
        gs pos=n
        lin ang=n scaled=b
        spcPct val=n
        spcPts val=n
        docPr id=n
        cNvPr id=n
        sldId id=n
        sldSz cx,cy=n type=slideSize
        ph type=placeholder idx=n sz=partSize orient=vert
        row r,s,outlineLevel=n spans=r ht,dyDescent=n customHeight,hidden,thickBot,thickTop,customFormat=b
        c r=r s,cm,vm=n ph=b
        xf numFmtId,fontId,fillId,borderId,xfId=n applyNumberFormat,applyFont,applyFill,applyBorder,applyAlignment,applyProtection,quotePrefix,pivotButton=b
        alignment horizontal=align vertical=align wrapText,shrinkToFit=b indent,textRotation,readingOrder=n
        dimension ref=r
        mergeCell ref=r
        selection activeCell,sqref=r pane=pane activeCellId=n
        sheetView workbookViewId,zoomScale,zoomScaleNormal=n topLeftCell=r tabSelected,showGridLines=b view=view
        pane xSplit,ySplit=n topLeftCell=r activePane=pane state=paneState
        sheetFormatPr defaultRowHeight,baseColWidth,defaultColWidth=n
        pageMargins left,right,top,bottom,header,footer=n
        pageSetup paperSize,scale,horizontalDpi,verticalDpi,fitToWidth,fitToHeight=n orientation=orient
        workbookView xWindow,yWindow,windowWidth,windowHeight,tabRatio,activeTab,firstSheet=n
        calcPr calcId=n
        sheet sheetId=n
        sst count,uniqueCount=n
        cfRule type=rule priority,dxfId,rank=n operator=operator timePeriod=period
        clrSchemeMapping bg1,t1,bg2,t2,accent1,accent2,accent3,accent4,accent5,accent6,hyperlink,followedHyperlink=theme
        group editas=editas fillcolor,strokecolor=k
        shape fillcolor,strokecolor=k
        rect fillcolor,strokecolor=k
        roundrect fillcolor,strokecolor=k
        oval fillcolor,strokecolor=k
        shapetype fillcolor,strokecolor=k
        line strokecolor=k
        fill color,color2=k
        stroke color,color2=k
        dataBinding storeItemID=g
        webextension id=g
        """;

    private static readonly Dictionary<string, string> Lists = new(StringComparer.Ordinal)
    {
        ["lineRule"] = "auto exact atLeast",
        ["orient"] = "portrait landscape default",
        ["tab"] = "clear start center end decimal bar num left right",
        ["leader"] = "none dot hyphen underscore heavy middleDot",
        ["widthType"] = "nil pct dxa auto",
        ["border"] = "nil none single thick double dotted dashed dotDash dotDotDash triple wave doubleWave dashSmallGap dashDotStroked threeDEmboss threeDEngrave outset inset",
        ["theme"] = "dark1 light1 dark2 light2 accent1 accent2 accent3 accent4 accent5 accent6 hyperlink followedHyperlink none background1 text1 background2 text2 dk1 lt1 dk2 lt2 bg1 tx1 bg2 tx2 hlink folHlink phClr",
        ["align"] = "start center end both distribute left right top bottom baseline auto justify general fill centerContinuous distributed",
        ["vertAlign"] = "baseline superscript subscript",
        ["direction"] = "lrTb tbRl btLr lrTbV tbRlV tbLrV tb rl lr tbV rlV lrV",
        ["underline"] = "single words double thick dotted dottedHeavy dash dashedHeavy dashLong dashLongHeavy dotDash dashDotHeavy dotDotDash dashDotDotHeavy wave wavyHeavy wavyDouble none sng dbl heavy dotDashHeavy dotDotDashHeavy",
        ["highlight"] = "black blue cyan green magenta red yellow white darkBlue darkCyan darkGreen darkMagenta darkRed darkYellow darkGray lightGray none",
        ["pattern"] = "nil clear solid horzStripe vertStripe reverseDiagStripe diagStripe horzCross diagCross thinHorzStripe thinVertStripe thinReverseDiagStripe thinDiagStripe thinHorzCross thinDiagCross pct5 pct10 pct12 pct15 pct20 pct25 pct30 pct35 pct37 pct40 pct45 pct50 pct55 pct60 pct62 pct65 pct70 pct75 pct80 pct85 pct87 pct90 pct95",
        ["anchor"] = "text margin page",
        ["frameWrap"] = "auto notBeside around tight through none",
        ["gridType"] = "default lines linesAndChars snapToChars",
        ["relativeFrom"] = "margin page column character leftMargin rightMargin insideMargin outsideMargin paragraph line topMargin bottomMargin",
        ["lineCap"] = "rnd sq flat",
        ["compound"] = "sng dbl thickThin thinThick tri",
        ["penAlign"] = "ctr in",
        ["strike"] = "noStrike sngStrike dblStrike",
        ["textCap"] = "none small all",
        ["algn"] = "l ctr r just justLow dist thaiDist t b",
        ["fontAlign"] = "auto t ctr base b",
        ["bodyWrap"] = "none square",
        ["vert"] = "horz vert vert270 wordArtVert eaVert mongolianVert wordArtVertRtl",
        ["slideSize"] = "screen4x3 letter A4 35mm overhead banner custom ledger A3 B4ISO B5ISO B4JIS B5JIS hagakiCard screen16x9 screen16x10",
        ["placeholder"] = "title body ctrTitle subTitle dt sldNum ftr hdr obj chart tbl clipArt dgm media sldImg pic",
        ["partSize"] = "full half quarter",
        ["pane"] = "bottomRight topRight bottomLeft topLeft",
        ["paneState"] = "split frozen frozenSplit",
        ["view"] = "normal pageBreakPreview pageLayout",
        ["rule"] = "expression cellIs colorScale dataBar iconSet top10 uniqueValues duplicateValues containsText notContainsText beginsWith endsWith containsBlanks notContainsBlanks containsErrors notContainsErrors timePeriod aboveAverage",
        ["operator"] = "lessThan lessThanOrEqual equal notEqual greaterThanOrEqual greaterThan between notBetween containsText notContains beginsWith endsWith",
        ["period"] = "today yesterday tomorrow last7Days thisMonth lastMonth nextMonth thisWeek lastWeek nextWeek",
        ["editas"] = "canvas orgchart radial cycle stacked venn bullseye",

        // The colours a vector drawing may name.
        ["color"] = "black silver gray white maroon red purple fuchsia green lime olive yellow navy blue teal aqua orange cyan magenta none "
            + "buttonFace buttonText buttonShadow buttonHighlight window windowText windowFrame infoBackground infoText menu menuText highlight highlightText "
            + "threeDFace threeDShadow threeDDarkShadow threeDHighlight threeDLightShadow activeBorder activeCaption appWorkspace background captionText grayText inactiveBorder inactiveCaption inactiveCaptionText scrollbar fill",
    };

    // Chart settings keep their value in "val". Axis bounds and units are not among them: they are written along the axis.
    private static readonly HashSet<string> ChartNumbers = new(
        ("idx order ptCount gapWidth gapDepth overlap axId crossAx firstSliceAng holeSize size lblOffset style bubbleScale x y w h").Split(' '), StringComparer.Ordinal);

    private static readonly HashSet<string> ChartTruths = new(
        ("varyColors smooth delete auto showVal showCatName showSerName showPercent showLegendKey showBubbleSize showLeaderLines roundedCorners "
        + "date1904 autoTitleDeleted plotVisOnly overlay invertIfNegative showNegBubbles noMultiLvlLbl autoZero").Split(' '), StringComparer.Ordinal);

    private static readonly Dictionary<string, string> ChartWords = new(StringComparer.Ordinal)
    {
        ["symbol"] = "circle dash diamond dot none picture plus square star triangle x auto",
        ["axPos"] = "b l r t",
        ["crosses"] = "autoZero max min",
        ["majorTickMark"] = "cross in none out",
        ["minorTickMark"] = "cross in none out",
        ["tickLblPos"] = "high low nextTo none",
        ["barDir"] = "bar col",
        ["grouping"] = "percentStacked clustered standard stacked",
        ["legendPos"] = "b tr l r t",
        ["dispBlanksAs"] = "span gap zero",
        ["lblAlgn"] = "ctr l r",
        ["orientation"] = "maxMin minMax",
        ["layoutTarget"] = "inner outer",
        ["xMode"] = "edge factor",
        ["yMode"] = "edge factor",
        ["scatterStyle"] = "none line lineMarker marker smooth smoothMarker",
        ["radarStyle"] = "standard marker filled",
        ["shape"] = "cone coneToMax box cylinder pyramid pyramidToMax",
    };

    private static readonly Dictionary<(string Element, string Attribute), string> Settings = Parse();

    private static readonly System.Buffers.SearchValues<char> Hex = System.Buffers.SearchValues.Create("0123456789ABCDEFabcdef");

    private static readonly System.Buffers.SearchValues<char> Digits = System.Buffers.SearchValues.Create("0123456789.-+");

    private static readonly System.Buffers.SearchValues<char> Spans = System.Buffers.SearchValues.Create("0123456789: ");

    private static Dictionary<(string, string), string> Parse()
    {
        var settings = new Dictionary<(string, string), string>();
        foreach (string line in Table.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            string[] parts = line.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            foreach (string part in parts.AsSpan(1))
            {
                int equals = part.IndexOf('=', StringComparison.Ordinal);
                foreach (string attribute in part[..equals].Split(','))
                {
                    settings.Add((parts[0], attribute), part[(equals + 1)..]);
                }
            }
        }

        return settings;
    }

    // Whether the value of this attribute of an element of a known namespace is a setting, not something to search.
    public static bool IsSetting(string? elementFamily, string element, string attributeNamespace, string attribute, string value)
    {
        if (elementFamily is null || value.Length == 0 || value.Length > 64 || CheckVocabulary.Family(attributeNamespace) is null)
        {
            return false;
        }

        // The type the core properties give their dates.
        if (attribute == "type" && attributeNamespace == "http://www.w3.org/2001/XMLSchema-instance")
        {
            return value == "dcterms:W3CDTF";
        }

        if (elementFamily == CheckVocabulary.Chart && attribute == "val")
        {
            return ChartNumbers.Contains(element) ? IsNumber(value)
                : ChartTruths.Contains(element) ? IsTruth(value)
                : ChartWords.TryGetValue(element, out string? words) && IsOneOf(words, value);
        }

        return Settings.TryGetValue((element, attribute), out string? kind) && Has(kind, value);
    }

    // Where a drawn comment or control of a sheet sits: the three elements of its legacy drawing that hold only numbers.
    public static bool IsPlacement(string ns, string element, string text) => ns == "urn:schemas-microsoft-com:office:excel" && element is "Anchor" or "Row" or "Column"
        && !text.AsSpan().ContainsAnyExcept(Placements);

    private static readonly System.Buffers.SearchValues<char> Placements = System.Buffers.SearchValues.Create("0123456789, \r\n\t");

    private static bool Has(string kind, string value) => kind switch
    {
        "n" => IsNumber(value),
        "b" => IsTruth(value),
        "h" => value == "auto" || IsHex(value),
        "k" => IsColor(value),
        // An identifier of 128 bits, with or without braces.
        "g" => Guid.TryParseExact(value, "B", out _) || Guid.TryParseExact(value, "D", out _),
        // Lists of numbers (the columns a row spans) and of cell references.
        "r" => !value.AsSpan().ContainsAnyExcept(Spans) || IsReference(value),
        _ => IsOneOf(Lists[kind], value),
    };

    private static bool IsOneOf(string words, string value)
    {
        foreach (Range word in words.AsSpan().Split(' '))
        {
            if (words.AsSpan(word).SequenceEqual(value))
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsTruth(string value) => value is "true" or "false" or "on" or "off" or "0" or "1" or "t" or "f";

    private static bool IsHex(string value) => value.Length is 2 or 4 or 6 or 8 && !value.AsSpan().ContainsAnyExcept(Hex);

    // #rrggbb or a name, with its place in the palette after it.
    private static bool IsColor(string value)
    {
        if (value.IndexOf(" [", StringComparison.Ordinal) is > 0 and int palette && value[^1] == ']')
        {
            ReadOnlySpan<char> index = value.AsSpan(palette + 2, value.Length - palette - 3);
            if (index.Length is 0 or > 6 || index.ContainsAnyExceptInRange('0', '9'))
            {
                return false;
            }

            value = value[..palette];
        }

        return (value.Length is 4 or 7 && value[0] == '#' && !value.AsSpan(1).ContainsAnyExcept(Hex)) || IsOneOf(Lists["color"], value);
    }

    // A number, with a unit or a percent sign if it has one.
    private static bool IsNumber(string value)
    {
        ReadOnlySpan<char> number = value;
        if (number[^1] == '%')
        {
            number = number[..^1];
        }
        else if (number.Length > 2 && number[^2..] is "pt" or "in" or "mm" or "cm" or "pc" or "pi")
        {
            number = number[..^2];
        }

        return number.Length > 0 && !number.ContainsAnyExcept(Digits) && double.TryParse(number, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _);
    }

    private static bool IsReference(string value) => char.IsAsciiLetterUpper(value[0] == '$' && value.Length > 1 ? value[1] : value[0])
        && value.AsSpan().ContainsAnyInRange('0', '9') && CheckVocabulary.IsAddress(value);
}
