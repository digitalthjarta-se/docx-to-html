using System.Xml.Linq;
using static DocxToHtml.Converter;
using static DocxToHtml.WordXml;

namespace DocxToHtml;

internal sealed partial class Renderer
{
    private static readonly HashSet<XName> WrapperBlocks = [W + "ins", W + "moveTo", W + "customXml"];
    private static readonly HashSet<XName> RemovedBlocks = [W + "del", W + "moveFrom"];

    private sealed class BlockContext(XElement parent, Dictionary<int, ListInfo> typedLists, Dictionary<int, int> headings)
    {
        public XElement Parent { get; } = parent;
        public Dictionary<int, ListInfo> TypedLists { get; } = typedLists;
        public Dictionary<int, int> Headings { get; } = headings;
        public ListStack Lists { get; } = new();
    }

    private void RenderBlocks(XElement parent, List<XElement> blocks)
    {
        ChargeWork(blocks.Count);
        var context = new BlockContext(parent, FindTypedLists(blocks), HeadingRanksFor(blocks));
        for (int i = 0; i < blocks.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            RenderBlock(context, blocks[i], i);
        }
    }

    private Dictionary<int, int> HeadingRanksFor(List<XElement> blocks)
    {
        if (blocks.Count == 0 || !blocks.All(bodyBlocks.Contains)) return FindHeadings(blocks);
        return blocks.Select((block, index) => (block, index))
            .Where(item => bodyHeadingRanks.ContainsKey(item.block))
            .ToDictionary(item => item.index, item => bodyHeadingRanks[item.block]);
    }

    private void RenderBlock(BlockContext context, XElement block, int index)
    {
        var name = block.Name;
        if (name == W + "p") RenderParagraphBlock(context, block, index);
        else if (name == W + "tbl") RenderTableBlock(context, block);
        else if (name == W + "sdt") RenderNestedBlocks(context, block.Element(W + "sdtContent")?.Elements());
        else if (WrapperBlocks.Contains(name)) RenderNestedBlocks(context, block.Elements());
        else if (RemovedBlocks.Contains(name)) context.Lists.Clear();
        else if (name == W + "bookmarkStart") RenderBookmarkBlock(context, block);
        else if (name != W + "bookmarkEnd") Warn("BLOCK_OMITTED", $"Unsupported block {name.LocalName} omitted.", block);
    }

    private void RenderNestedBlocks(BlockContext context, IEnumerable<XElement>? children)
    {
        context.Lists.Clear();
        if (children is not null) RenderBlocks(context.Parent, children.ToList());
    }

    private void RenderBookmarkBlock(BlockContext context, XElement block)
    {
        context.Lists.Clear();
        AddBookmark(context.Parent, block);
    }

    private void RenderParagraphBlock(BlockContext context, XElement block, int index)
    {
        if (TryRenderNumberedHeading(context, block)) return;
        var list = ExplicitList(block) ?? TypedListAt(context, index);
        if (list is { } info)
        {
            RenderListItem(context, block, info);
            return;
        }
        if (TryAttachParagraphContinuation(context, block, index)) return;
        context.Lists.Clear();
        context.Parent.Add(Paragraph(block, true, context.Headings.GetValueOrDefault(index)));
    }

    private static ListInfo? TypedListAt(BlockContext context, int index) =>
        context.TypedLists.TryGetValue(index, out var typed) ? typed : null;

    private void RenderListItem(BlockContext context, XElement block, ListInfo list)
    {
        int start = NextListNumber(list);
        var item = OpenListItem(context, block, list, start);
        var paragraph = Paragraph(block, true);
        if (list.Strip > 0) StripPrefix(paragraph, list.Strip);
        item.Add(paragraph);
    }

    private XElement OpenListItem(BlockContext context, XElement block, ListInfo list, int start)
    {
        var lists = context.Lists;
        lists.PopIncompatible(list.Level, list.Key);
        if (lists.CanContinue(list.Level)) return lists.AddSibling(list);
        if (lists.SkipsLevel(list.Level))
            Warn("LIST_LEVEL_GAP", "A numbering level was skipped; the list was nested at the nearest available level.", block);
        return lists.OpenNested(context.Parent, CreateListElement(list, start), list);
    }

    private static XElement CreateListElement(ListInfo list, int start)
    {
        var element = new XElement(list.Tag);
        if (list.Tag == "ol" && start != 1) element.SetAttributeValue("start", start);
        if (list.Type is not null) element.SetAttributeValue("type", list.Type);
        return element;
    }

    private int? ActiveListIndent(BlockContext context) =>
        options.InferListContinuations && context.Lists.TopIndent is > 0 and var indent ? indent : null;

    private bool TryAttachParagraphContinuation(BlockContext context, XElement block, int index)
    {
        int indent = Int(ParagraphIndent(block), 0);
        if (ActiveListIndent(context) is not { } listIndent || indent < listIndent) return false;
        if (!IsPlainParagraph(block) || context.Headings.ContainsKey(index)) return false;
        context.Lists.CurrentItem.Add(Paragraph(block, false));
        Warn("LIST_CONTINUATION_INFERRED", "An indented paragraph was attached to the preceding list item.", block);
        return true;
    }

    private bool IsPlainParagraph(XElement block) =>
        EffectiveProperty(block, "numPr") is null && HeadingLevel(block) is null && SectionBreak(block) is null;

    private void RenderTableBlock(BlockContext context, XElement block)
    {
        if (ActiveListIndent(context) is { } listIndent && TableIndentReaches(block, listIndent))
        {
            context.Lists.CurrentItem.Add(Table(block));
            Warn("LIST_CONTINUATION_INFERRED", "An indented table was attached to the preceding list item.", block);
            return;
        }
        context.Lists.Clear();
        context.Parent.Add(Table(block));
    }

    private static bool TableIndentReaches(XElement table, int listIndent)
    {
        var indent = table.Element(W + "tblPr")?.Element(W + "tblInd");
        if ((string?)indent?.Attribute(W + "type") is not (null or "dxa")) return false;
        return Int((string?)indent?.Attribute(W + "w"), 0) >= listIndent;
    }
}
