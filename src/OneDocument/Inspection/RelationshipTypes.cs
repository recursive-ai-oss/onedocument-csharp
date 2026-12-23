namespace RecursiveAI.OneDocument.Inspection;

/// <summary>
/// The relationship types of the standard (ECMA-376) and of Office's extensions. A part that only other types lead to is something
/// inspection does not know, and is named as not checked.
/// </summary>
internal static class RelationshipTypes
{
    private static readonly HashSet<string> s_names = new(StringComparer.OrdinalIgnoreCase)
    {
        // Package.
        "officeDocument", "core-properties", "extended-properties", "custom-properties", "thumbnail", "origin", "signature", "certificate",
        "classificationlabels", "extensibility", "userCustomization", "webextension", "webextensiontaskpanes",

        // Shared.
        "theme", "themeOverride", "themeManager", "image", "hdphoto", "media", "video", "audio", "model3d", "hyperlink", "oleObject", "package",
        "control", "activeXControlBinary", "ctrlProp", "customXml", "customXmlProps", "customData", "customDataProps", "printerSettings",
        "drawing", "vmlDrawing", "chart", "chartEx", "chartStyle", "chartColorStyle", "chartUserShapes", "diagramData", "diagramLayout",
        "diagramQuickStyle", "diagramColors", "diagramDrawing", "legacyDiagramText", "legacyDocTextInfo", "downRev", "ink",
        "vbaProject", "vbaProjectSignature", "vbaProjectSignatureAgile", "vbaProjectSignatureV3",

        // WordprocessingML.
        "styles", "stylesWithEffects", "settings", "webSettings", "fontTable", "font", "numbering", "footnotes", "endnotes", "header", "footer",
        "comments", "commentsExtended", "commentsIds", "commentsExtensible", "people", "glossaryDocument", "attachedTemplate", "aFChunk",
        "subDocument", "frame", "mailMergeSource", "mailMergeHeaderSource", "recipientData", "attachedToolbars", "keyMapCustomizations",
        "wordVbaData",

        // SpreadsheetML.
        "worksheet", "chartsheet", "dialogsheet", "xlMacrosheet", "xlIntlMacrosheet", "sharedStrings", "calcChain", "externalLink",
        "externalLinkPath", "externalLinkLongPath", "xlPathMissing", "xlStartup", "xlAlternateStartup", "xlLibrary", "connections",
        "queryTable", "pivotTable", "pivotCacheDefinition", "pivotCacheRecords", "table", "tableSingleCells", "xmlMaps", "customProperty",
        "volatileDependencies", "sheetMetadata", "usernames", "revisionHeaders", "revisionLog", "threadedComment", "person", "slicer",
        "slicerCache", "timeline", "timelineCache", "rdRichValue", "rdRichValueStructure", "rdRichValueTypes", "rdRichValueWebImage", "rdArray",
        "rdSupportingPropertyBag", "rdSupportingPropertyBagStructure", "richStyles", "richValueRel", "featurePropertyBag", "Python",
        "namedSheetView", "documenttasks", "powerPivotData", "xlBinaryIndex",

        // PresentationML.
        "slide", "slideLayout", "slideMaster", "slideUpdateInfo", "notesSlide", "notesMaster", "handoutMaster", "commentAuthors", "authors",
        "presProps", "viewProps", "tableStyles", "tags", "revisionInfo", "changesInfo", "track",
    };

    // The categories find these parts by their content type, so under a general XML type their contents go unexamined.
    private static readonly HashSet<string> s_byContentType = new(StringComparer.OrdinalIgnoreCase)
    {
        "comments", "commentsExtended", "commentsIds", "commentsExtensible", "commentAuthors", "authors", "people", "person", "threadedComment",
        "notesSlide", "notesMaster", "handoutMaster", "header", "footer", "footnotes", "endnotes", "settings", "numbering", "glossaryDocument",
        "worksheet", "chartsheet", "dialogsheet", "xlMacrosheet", "sharedStrings", "externalLink", "connections", "queryTable",
        "pivotCacheDefinition", "pivotCacheRecords", "slide", "slideLayout", "slideMaster", "tags", "revisionInfo", "changesInfo",
        "revisionHeaders", "revisionLog", "usernames", "ink", "webextension", "webextensiontaskpanes",
    };

    private static string Name(string type) => type[(type.LastIndexOf('/') + 1)..];

    internal static bool IsKnown(string type) =>
        (type.StartsWith("http://schemas.openxmlformats.org/", StringComparison.OrdinalIgnoreCase)
            || type.StartsWith("http://schemas.microsoft.com/", StringComparison.OrdinalIgnoreCase)
            || type.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.OrdinalIgnoreCase))
        && s_names.Contains(Name(type));

    internal static bool NeedsContentType(string type) => s_byContentType.Contains(Name(type));
}
