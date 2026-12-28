using System;
using System.Collections.Generic;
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
    /// The evaluation of an expression stores nodes, for example for the function <c>last</c>. This is the maximum count
    /// of stored nodes. A stored node needs approximately 100 bytes.
    /// </summary>
    private const long MaxStoredNodes = 2_000_000;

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
        if (GetMaxStoredNodes(xml, xpath) > MaxStoredNodes)
            return XLError.IncompatibleValue;

        try
        {
            using var reader = XmlReader.Create(new StringReader(xml), ReaderSettings);
            var navigator = new CancellableNavigator(ctx, new XPathDocument(reader).CreateNavigator());
            var expression = XPathExpression.Compile(xpath);
            expression.SetContext(GetNamespaces(navigator, xpath));

            // Excel accepts only an expression that selects nodes, so e.g. count(//a) is an error.
            if (expression.ReturnType != XPathResultType.NodeSet)
                return XLError.IncompatibleValue;

            // The limit of the stored nodes also limits the count of the values.
            var nodes = navigator.Select(expression);
            var values = new List<ScalarValue>();
            var firstNamespace = 0;
            XPathNavigator? element = null;
            while (nodes.MoveNext())
            {
                var node = nodes.Current!;
                var value = GetValue(ctx, node);
                if (node.NodeType != XPathNodeType.Namespace)
                {
                    values.Add(value);
                    continue;
                }

                // The navigator has the namespace of the prefix xml after the other namespaces of an element. Excel has it before them.
                var parent = node.Clone();
                parent.MoveToParent();
                if (element is null || !parent.IsSamePosition(element))
                    (element, firstNamespace) = (parent, values.Count);

                values.Insert(node.LocalName == "xml" ? firstNamespace : values.Count, value);
            }

            if (values.Count <= 1)
                return values.Count == 0 ? XLError.IncompatibleValue : values[0].ToAnyValue();

            var column = ctx.AllocateArray<ScalarValue>(values.Count, 1);
            for (var i = 0; i < values.Count; ++i)
                column[i, 0] = values[i];

            return new ConstArray(column);
        }
        catch (Exception e) when (e is XmlException or XPathException)
        {
            return XLError.IncompatibleValue;
        }
    }

    /// <summary>
    /// Get the upper limit of the count of nodes that the evaluation stores at the same time. Each step, predicate and
    /// union of the expression stores each node of the document at most one time.
    /// </summary>
    private static long GetMaxStoredNodes(string xml, string xpath)
    {
        // A tag has at most one element, and at most one text is before it.
        var tags = (long)xml.AsSpan().Count('<');
        var nodes = 2 * tags + xml.AsSpan().Count('=');

        // Each element has a node for each namespace of its parent elements and for the prefix xml.
        if (xpath.Contains("namespace") && xpath.Contains("::"))
            nodes += tags * (xml.AsSpan().Count("xmlns") + 1);

        var parts = 1;
        foreach (var c in xpath)
        {
            if (c is '/' or '[' or '|' or ':')
                parts++;
        }

        return nodes * parts;
    }

    /// <summary>
    /// Get the value of an element, an attribute or a namespace. Excel gives an error for the other nodes and for a node
    /// without a text.
    /// </summary>
    private static ScalarValue GetValue(CalcContext ctx, XPathNavigator node)
    {
        var text = node.NodeType switch
        {
            XPathNodeType.Attribute or XPathNodeType.Namespace => node.Value,
            XPathNodeType.Element => GetOwnText(node),
            _ => string.Empty,
        };

        text = text.Trim(' ', '\t', '\r', '\n');
        if (text.Length == 0)
            return XLError.IncompatibleValue;

        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
            return true;

        if (text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            return false;

        return ScalarValue.TextToNumber(text, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem).TryPickT0(out var number, out _) ? number : text;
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
    /// Get the prefixes that the document declares. If a prefix has more than one namespace, the expression can't use it.
    /// </summary>
    private static XmlNamespaceManager GetNamespaces(XPathNavigator document, string xpath)
    {
        var namespaces = new XmlNamespaceManager(document.NameTable);
        if (!xpath.Contains(':'))
            return namespaces;

        HashSet<string>? ambiguousPrefixes = null;
        var element = document.Clone();
        while (element.MoveToFollowing(XPathNodeType.Element))
        {
            var declaration = element.Clone();
            for (var hasNext = declaration.MoveToFirstNamespace(XPathNamespaceScope.Local); hasNext; hasNext = declaration.MoveToNextNamespace(XPathNamespaceScope.Local))
            {
                var prefix = declaration.LocalName;
                if (prefix.Length == 0)
                    continue;

                if (!namespaces.HasNamespace(prefix))
                    namespaces.AddNamespace(prefix, declaration.Value);
                else if (namespaces.LookupNamespace(prefix) != declaration.Value)
                    (ambiguousPrefixes ??= []).Add(prefix);
            }
        }

        // The evaluation refuses a prefix without a namespace.
        if (ambiguousPrefixes is not null)
        {
            foreach (var prefix in ambiguousPrefixes)
                namespaces.RemoveNamespace(prefix, namespaces.LookupNamespace(prefix)!);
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

        public override XPathNavigator Clone()
        {
            _state.Context.ThrowIfCancelled();
            return new CancellableNavigator(_state, _node.Clone());
        }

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
