using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class StyleTests
{
    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void InheritedHeadingAndFormattingCanBeOverridden(Context context)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"base\"><w:pPr><w:outlineLvl w:val=\"2\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:styleId=\"custom\"><w:basedOn w:val=\"base\"/></w:style></w:styles>";
        var xml = Wrap(Surround(context, "<w:p><w:pPr><w:pStyle w:val=\"custom\"/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>"));
        var part = Part("word/styles.xml", styles);
        var doc = Html(new Converter().ConvertXml(xml, [part]).Html);
        Assert.Equal("Heading", doc.QuerySelector("h3 [data-docx-bold=true]")?.TextContent);
    }

    [Fact]
    public void DocumentDefaultsAndDefaultStyleApplyUnlessDirectlyOverridden()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"24\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:rPr><w:b/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:r><w:t>Default</w:t></w:r><w:r><w:rPr><w:b w:val=\"0\"/><w:sz w:val=\"18\"/></w:rPr><w:t>Override</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml, [Part("word/styles.xml", styles)]);
        var doc = Html(result.Html);
        Assert.Equal("center", doc.QuerySelector("p")!.GetAttribute("data-docx-align"));
        Assert.Equal("Default", doc.QuerySelector("[data-docx-size='24'][data-docx-bold=true]")?.TextContent);
        Assert.Equal("Override", doc.QuerySelector("[data-docx-size='18']:not([data-docx-bold])")?.TextContent);
    }

    [Fact]
    public void StyleTogglePropertiesFollowInheritanceAndDirectOverride()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"base\"><w:rPr><w:b/></w:rPr></w:style><w:style w:styleId=\"child\"><w:basedOn w:val=\"base\"/><w:rPr><w:b/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"child\"/></w:pPr><w:r><w:t>Off</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>On</w:t></w:r></w:p>");
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/styles.xml", styles)]).Html);
        Assert.Equal("On", doc.QuerySelector("[data-docx-bold=true]")?.TextContent);
        Assert.Equal("OffOn", doc.QuerySelector("p")?.TextContent);
    }

    [Fact]
    public void CyclicStylesAreReportedWithoutLosingText()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"a\"><w:basedOn w:val=\"b\"/></w:style><w:style w:styleId=\"b\"><w:basedOn w:val=\"a\"/></w:style></w:styles>";
        var xml = Wrap(P("before") + "<w:p><w:pPr><w:pStyle w:val=\"a\"/></w:pPr><w:r><w:t>cycle</w:t></w:r></w:p>" + P("after"));
        var result = new Converter().ConvertXml(xml, [Part("word/styles.xml", styles)]);
        Assert.Contains("cycle", result.Html);
        Assert.Single(result.Diagnostics.Where(d => d.Code == "STYLE_CYCLE"));
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void MissingCharacterAndBaseStylesAreReportedWithoutLosingText(Context context)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"character\" w:styleId=\"Child\"><w:basedOn w:val=\"MissingBase\"/></w:style></w:styles>";
        var paragraph = "<w:p><w:r><w:rPr><w:rStyle w:val=\"Child\"/></w:rPr><w:t>Child</w:t></w:r>" +
            "<w:r><w:rPr><w:rStyle w:val=\"MissingCharacter\"/></w:rPr><w:t>Missing</w:t></w:r></w:p>";
        var result = new Converter().ConvertXml(Wrap(Surround(context, paragraph)),
            [Part("word/styles.xml", styles)]);
        Assert.Contains("ChildMissing", Html(result.Html).Body!.TextContent);
        Assert.Contains(result.Diagnostics, d => d.Code == "STYLE_MISSING" && d.Message.Contains("base", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(result.Diagnostics, d => d.Code == "STYLE_MISSING" && d.Message.Contains("character", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void CharacterStyleOverridesParagraphStyleAndDirectFormattingWins()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"p\"><w:rPr><w:color w:val=\"112233\"/></w:rPr></w:style><w:style w:styleId=\"c\"><w:rPr><w:color w:val=\"445566\"/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"p\"/></w:pPr><w:r><w:rPr><w:rStyle w:val=\"c\"/></w:rPr><w:t>Character</w:t></w:r><w:r><w:rPr><w:rStyle w:val=\"c\"/><w:color w:val=\"778899\"/></w:rPr><w:t>Direct</w:t></w:r></w:p>");
        var doc = Html(new Converter().ConvertXml(xml, [Part("word/styles.xml", styles)]).Html);
        Assert.Equal("Character", doc.QuerySelector("[data-docx-color='445566']")?.TextContent);
        Assert.Equal("Direct", doc.QuerySelector("[data-docx-color='778899']")?.TextContent);
    }

    [Fact]
    public void PartialDirectFontPropertiesRetainInheritedAttributes()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:styleId=\"base\"><w:rPr><w:rFonts w:ascii=\"Inherited\"/><w:lang w:val=\"sv\"/></w:rPr></w:style></w:styles>";
        var xml = Wrap("<w:p><w:pPr><w:pStyle w:val=\"base\"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia=\"Other\"/><w:lang w:eastAsia=\"ja\"/></w:rPr><w:t>Text</w:t></w:r></w:p>");
        var span = Html(new Converter().ConvertXml(xml, [Part("word/styles.xml", styles)]).Html).QuerySelector("span");
        Assert.Equal("Inherited", span?.GetAttribute("data-docx-font"));
        Assert.Equal("sv", span?.GetAttribute("lang"));
    }

    [Fact]
    public void ThemeFontsAndColorsAreResolvedFromSupportingParts()
    {
        const string drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var theme = $"<a:theme xmlns:a=\"{drawing}\"><a:themeElements><a:clrScheme name=\"Test\"><a:accent1><a:srgbClr val=\"123456\"/></a:accent1></a:clrScheme><a:fontScheme name=\"Test\"><a:minorFont><a:latin typeface=\"Example Sans\"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>";
        var xml = Wrap("<w:p><w:r><w:rPr><w:rFonts w:asciiTheme=\"minorHAnsi\"/><w:color w:themeColor=\"accent1\"/></w:rPr><w:t>Theme</w:t></w:r></w:p>");
        var result = new Converter().ConvertXml(xml, [Part("word/theme/theme1.xml", theme)]);
        var span = Html(result.Html).QuerySelector("span");
        Assert.Equal("Example Sans", span?.GetAttribute("data-docx-font"));
        Assert.Equal("123456", span?.GetAttribute("data-docx-color"));
        var tinted = new Converter().ConvertXml(xml.Replace("w:themeColor=\"accent1\"", "w:themeColor=\"accent1\" w:themeTint=\"80\""), [Part("word/theme/theme1.xml", theme)]);
        Assert.Equal("5699DC", Html(tinted.Html).QuerySelector("span")?.GetAttribute("data-docx-color"));
    }

    [Fact]
    public void InvalidOptionalThemeColorFallsBackWithDiagnostic()
    {
        var xml = Wrap("<w:p><w:r><w:rPr><w:color w:themeColor=\"bad value\" w:val=\"112233\"/></w:rPr><w:t>Text</w:t></w:r></w:p>");
        var theme = "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:clrScheme name=\"Test\"/></a:themeElements></a:theme>";
        var result = new Converter().ConvertXml(xml, [Part("word/theme/theme1.xml", theme)]);
        Assert.Equal("112233", Html(result.Html).QuerySelector("span")?.GetAttribute("data-docx-color"));
        AssertDiagnostics(result, "THEME_COLOR_UNRESOLVED");
    }

    [Theory]
    [InlineData(Context.Isolated)]
    [InlineData(Context.Surrounded)]
    public void CharacterStyleMappingsExpressExplicitInlineSemantics(Context context)
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"character\" w:styleId=\"Child\"><w:basedOn w:val=\"Important\"/></w:style><w:style w:type=\"character\" w:styleId=\"Important\"/></w:styles>";
        var paragraph = "<w:p><w:r><w:rPr><w:rStyle w:val=\"Child\"/><w:b/></w:rPr><w:t>Important</w:t></w:r>" +
            "<w:r><w:rPr><w:rStyle w:val=\"Other\"/></w:rPr><w:t>ordinary</w:t></w:r></w:p>";
        var options = new ConversionOptions
        {
            InlineStyleMappings = new Dictionary<string, InlineSemanticStyle> { ["Important"] = InlineSemanticStyle.Strong },
            SemanticBoldItalic = true
        };
        var result = new Converter().ConvertXml(Wrap(Surround(context, paragraph)),
            [Part("word/styles.xml", styles)], options);
        var doc = Html(result.Html);
        Assert.Equal("Important", doc.QuerySelector("strong")?.TextContent);
        Assert.Single(doc.QuerySelectorAll("strong"));
        Assert.DoesNotContain(doc.QuerySelectorAll("strong"), element => element.TextContent.Contains("ordinary", StringComparison.Ordinal));
    }

    [Fact]
    public void DirectCharacterStyleMappingOverridesInheritedMapping()
    {
        var styles = $"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"character\" w:styleId=\"Child\"><w:basedOn w:val=\"Base\"/></w:style><w:style w:type=\"character\" w:styleId=\"Base\"/></w:styles>";
        var text = "<w:p><w:r><w:rPr><w:rStyle w:val=\"Child\"/><w:b/></w:rPr><w:t>Mapped</w:t></w:r></w:p>";
        var part = Part("word/styles.xml", styles);
        var options = new ConversionOptions { InlineStyleMappings = new Dictionary<string, InlineSemanticStyle> { ["Base"] = InlineSemanticStyle.Strong, ["Child"] = InlineSemanticStyle.Emphasis } };
        var doc = Html(new Converter().ConvertXml(Wrap(text), [part], options).Html);
        Assert.Equal("Mapped", doc.QuerySelector("em")?.TextContent);
        Assert.Empty(doc.QuerySelectorAll("strong"));
        Assert.NotNull(doc.QuerySelector("[data-docx-bold=true]"));
        Assert.Throws<ArgumentException>(() => new Converter().ConvertXml(Wrap(text), options: new() { InlineStyleMappings = new Dictionary<string, InlineSemanticStyle> { ["Bad"] = (InlineSemanticStyle)4 } }));
    }

    [Fact]
    public void ExplicitFormattingProducesStableDiagnosticsAndLocations()
    {
        var result = new Converter().ConvertXml(Wrap(P("before") + "<w:p><w:pPr><w:pStyle w:val=\"Missing\"/></w:pPr><w:r><w:t>kept</w:t></w:r></w:p>"));
        var diagnostic = Assert.Single(result.Diagnostics.Where(d => d.Code == "STYLE_MISSING"));
        Assert.Equal(DiagnosticSeverity.Warning, diagnostic.Severity);
        Assert.Equal("word/document.xml", diagnostic.Part);
        Assert.NotNull(diagnostic.Location);
        Assert.EndsWith("/p[2]", diagnostic.Location);
    }
}
