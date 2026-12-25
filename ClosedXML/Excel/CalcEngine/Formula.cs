namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// A non-state representation of a formula that can be used by many cells.
    /// </summary>
    internal class Formula
    {
        public Formula(string text, ValueNode root)
        {
            AstRoot = root;
            Text = text;
        }

        /// <summary>Text of the formula.</summary>
        public string Text { get; }

        public ValueNode AstRoot { get; }

        /// <summary>
        /// Mark the operation that gives the result of the formula. Excel does not do this for an operation in braces.
        /// The last operation can also be the result of a lambda, e.g. <c>LAMBDA(a,b,a-b)(A1,B1)</c>.
        /// </summary>
        internal void MarkLastOperation()
        {
            var last = AstRoot is LambdaCallNode { Function: LambdaNode lambda } ? lambda.Result : AstRoot;
            if (last is BinaryNode { IsInBraces: false } operation)
                operation.IsLastOperation = true;
        }
    }
}
