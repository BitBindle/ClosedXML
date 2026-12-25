using System;
using System.IO;
using System.Text;
using System.Xml;
using System.Xml.XPath;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The function <c>FILTERXML</c>. It gets the values of the nodes that an XPath 1.0 expression selects.
/// </summary>
/// <remarks>
/// The size of the XML and of the expression has a limit, because a text has at most 32,767 characters.
/// </remarks>
internal static class XmlFilter
{
    /// <summary>
    /// No document type, no external entity and no access to a file or a network.
    /// </summary>
    private static readonly XmlReaderSettings ReaderSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
    };

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("FILTERXML", 2, 2, SignatureAdapter.AdaptTexts(FilterXml), FunctionFlags.Scalar | FunctionFlags.Future | FunctionFlags.ReturnsArray); // Returns the values of the nodes that an XPath expression selects
    }

    private static AnyValue FilterXml(CalcContext ctx, string xml, string xpath)
    {
        try
        {
            using var reader = XmlReader.Create(new StringReader(xml), ReaderSettings);
            var navigator = new CancellableNavigator(ctx, new XPathDocument(reader).CreateNavigator());
            var expression = XPathExpression.Compile(xpath);
            expression.SetContext(GetNamespaces(navigator, xpath));

            // Excel accepts only an expression that selects nodes, so e.g. count(//a) is an error.
            if (expression.ReturnType != XPathResultType.NodeSet)
                return XLError.IncompatibleValue;

            var nodes = navigator.Select(expression);
            var count = nodes.Count;
            if (count == 0)
                return XLError.IncompatibleValue;

            var values = ctx.AllocateArray<ScalarValue>(count, 1);
            for (var i = 0; nodes.MoveNext(); ++i)
                values[i, 0] = GetValue(ctx, nodes.Current!);

            return count == 1 ? values[0, 0].ToAnyValue() : new ConstArray(values);
        }
        catch (Exception e) when (e is XmlException or XPathException)
        {
            return XLError.IncompatibleValue;
        }
    }

    /// <summary>
    /// Get the value of an element or an attribute. Excel gives an error for the other nodes and for a node without a text.
    /// </summary>
    private static ScalarValue GetValue(CalcContext ctx, XPathNavigator node)
    {
        var text = node.NodeType switch
        {
            XPathNodeType.Attribute => node.Value,
            XPathNodeType.Element => GetOwnText(node),
            _ => string.Empty,
        };

        text = text.Trim(' ', '\t', '\r', '\n');
        if (text.Length == 0)
            return XLError.IncompatibleValue;

        return ScalarValue.TextToNumber(text, ctx.Culture, ctx.TimeProvider).TryPickT0(out var number, out _) ? number : text;
    }

    /// <summary>
    /// Get the text of an element without the text of its child elements. In Excel, <c>&lt;a&gt;1&lt;b&gt;2&lt;/b&gt;3&lt;/a&gt;</c>
    /// has the value 13.
    /// </summary>
    private static string GetOwnText(XPathNavigator element)
    {
        var child = element.Clone();
        if (!child.MoveToFirstChild())
            return string.Empty;

        var text = string.Empty;
        StringBuilder? builder = null;
        do
        {
            if (child.NodeType != XPathNodeType.Text)
                continue;

            if (text.Length == 0)
                text = child.Value;
            else
                (builder ??= new StringBuilder(text)).Append(child.Value);
        }
        while (child.MoveToNext());

        return builder?.ToString() ?? text;
    }

    /// <summary>
    /// Get the prefixes that the document declares. If the document declares a prefix more than one time, the expression
    /// uses the first declaration.
    /// </summary>
    private static XmlNamespaceManager GetNamespaces(XPathNavigator document, string xpath)
    {
        var namespaces = new XmlNamespaceManager(document.NameTable);
        if (!xpath.Contains(':'))
            return namespaces;

        var element = document.Clone();
        while (element.MoveToFollowing(XPathNodeType.Element))
        {
            var declaration = element.Clone();
            for (var hasNext = declaration.MoveToFirstNamespace(XPathNamespaceScope.Local); hasNext; hasNext = declaration.MoveToNextNamespace(XPathNamespaceScope.Local))
            {
                if (declaration.LocalName.Length > 0 && !namespaces.HasNamespace(declaration.LocalName))
                    namespaces.AddNamespace(declaration.LocalName, declaration.Value);
            }
        }

        return namespaces;
    }

    /// <summary>
    /// A navigator that stops an evaluation after a cancellation. The evaluation of an XPath expression has no parameter
    /// for a cancellation, but it calls the navigator for each node.
    /// </summary>
    private sealed class CancellableNavigator : XPathNavigator
    {
        /// <summary>
        /// The function <c>concat</c> can join the full text many times. This is the maximum count of characters that an
        /// expression can read from the texts that are longer than <see cref="ShortText"/>.
        /// </summary>
        private const int MaxLongTextLength = 16 * 1024 * 1024;

        private const int ShortText = 1024;

        private readonly State _state;
        private readonly XPathNavigator _node;

        public CancellableNavigator(CalcContext ctx, XPathNavigator node)
            : this(new State(ctx), node)
        {
        }

        private CancellableNavigator(State state, XPathNavigator node)
        {
            _state = state;
            _node = node;
        }

        public override string BaseURI => _node.BaseURI;

        public override bool IsEmptyElement => _node.IsEmptyElement;

        public override string LocalName => _node.LocalName;

        public override string Name => _node.Name;

        /// <summary>
        /// In Excel, a name without a prefix also selects an element of the default namespace. So the elements of the
        /// default namespace have no namespace.
        /// </summary>
        public override string NamespaceURI => _node.Prefix.Length == 0 ? string.Empty : _node.NamespaceURI;

        public override XmlNameTable NameTable => _node.NameTable;

        public override XPathNodeType NodeType => _node.NodeType;

        public override string Prefix => _node.Prefix;

        public override string Value
        {
            get
            {
                _state.Context.ThrowIfCancelled();
                var value = _node.Value;
                if (value.Length > ShortText && (_state.LongTextLength += value.Length) > MaxLongTextLength)
                    throw new XPathException("The expression reads too many characters.");

                return value;
            }
        }

        public override XPathNavigator Clone() => new CancellableNavigator(_state, _node.Clone());

        public override XmlNodeOrder ComparePosition(XPathNavigator? navigator) => _node.ComparePosition((navigator as CancellableNavigator)?._node);

        public override bool IsDescendant(XPathNavigator? navigator) => _node.IsDescendant((navigator as CancellableNavigator)?._node);

        public override bool IsSamePosition(XPathNavigator other) => other is CancellableNavigator navigator && _node.IsSamePosition(navigator._node);

        public override bool MoveTo(XPathNavigator other) => other is CancellableNavigator navigator && Check(_node.MoveTo(navigator._node));

        public override bool MoveToFirstAttribute() => Check(_node.MoveToFirstAttribute());

        public override bool MoveToFirstChild() => Check(_node.MoveToFirstChild());

        public override bool MoveToFirstNamespace(XPathNamespaceScope scope) => Check(_node.MoveToFirstNamespace(scope));

        public override bool MoveToId(string id) => Check(_node.MoveToId(id));

        public override bool MoveToNext() => Check(_node.MoveToNext());

        public override bool MoveToNextAttribute() => Check(_node.MoveToNextAttribute());

        public override bool MoveToNextNamespace(XPathNamespaceScope scope) => Check(_node.MoveToNextNamespace(scope));

        public override bool MoveToParent() => Check(_node.MoveToParent());

        public override bool MoveToPrevious() => Check(_node.MoveToPrevious());

        public override void MoveToRoot() => _node.MoveToRoot();

        private bool Check(bool hasMoved)
        {
            _state.Context.ThrowIfCancelled();
            return hasMoved;
        }

        private sealed class State(CalcContext context)
        {
            public CalcContext Context { get; } = context;

            public long LongTextLength { get; set; }
        }
    }
}
