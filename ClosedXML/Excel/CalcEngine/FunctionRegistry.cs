using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>Which parameters of a function allow ranges. That is important for implicit intersection.</summary>
    internal enum AllowRange
    {
        /// <summary>None of parameters allow ranges.</summary>
        None,

        /// <summary>All parameters allow ranges.</summary>
        All,

        /// <summary>All parameters except marked ones allow ranges.</summary>
        Except,

        /// <summary>Only marked parameters allow ranges.</summary>
        Only,
    }

    internal class FunctionRegistry
    {
        private readonly Dictionary<string, FunctionDefinition> _func = new(StringComparer.InvariantCultureIgnoreCase);

        internal IEnumerable<string> Names => _func.Keys;

        public bool TryGetFunc(string name, [NotNullWhen(true)] out FunctionDefinition? func)
        {
            return _func.TryGetValue(name, out func);
        }

        /// <summary>
        /// Add a function to the registry.
        /// </summary>
        /// <param name="functionName">Name of function in formulas.</param>
        /// <param name="minParams">Minimum number of parameters.</param>
        /// <param name="maxParams">Maximum number of parameters.</param>
        /// <param name="fn">A delegate of a function that will be called when function is supposed to be evaluated.</param>
        /// <param name="flags">Flags that indicate some additional info about function.</param>
        /// <param name="allowRanges">Which parameters allow ranges to be argument. Useful for array formulas.</param>
        /// <param name="markedParams">Index of parameter that is marked, start from 0</param>
        public void RegisterFunction(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags, AllowRange allowRanges = AllowRange.None, params int[] markedParams)
        {
            _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams));
        }

        /// <summary>
        /// Register a function with <see cref="FunctionDefinition.ResultParameters"/>.
        /// </summary>
        public void RegisterResultFunction(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags, (int First, int Last) resultParameters, AllowRange allowRanges, params int[] markedParams)
        {
            _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams) { ResultParameters = resultParameters });
        }

        /// <summary>
        /// Register a function with <see cref="FunctionDefinition.ResultParameters"/> and <see cref="FunctionDefinition.HasSingleResults"/>.
        /// </summary>
        public void RegisterSingleResultFunction(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags, (int First, int Last) resultParameters, AllowRange allowRanges, params int[] markedParams)
        {
            _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams) { ResultParameters = resultParameters, HasSingleResults = true });
        }

        /// <summary>
        /// Register a function with a <see cref="FunctionDefinition.CellParameter"/>.
        /// </summary>
        public void RegisterCellFunction(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags, int cellParameter, AllowRange allowRanges, params int[] markedParams)
        {
            _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams) { CellParameter = cellParameter });
        }

        /// <summary>
        /// Register a function with <see cref="FunctionDefinition.ResultParameters"/> and <see cref="FunctionDefinition.HasDefaultResult"/>.
        /// </summary>
        public void RegisterDefaultResultFunction(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags, (int First, int Last) resultParameters, AllowRange allowRanges, params int[] markedParams)
        {
            _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams) { ResultParameters = resultParameters, HasDefaultResult = true });
        }

        /// <summary>
        /// Register a function with a <see cref="FunctionDefinition.LambdaParameter"/>.
        /// </summary>
        public void RegisterLambdaFunction(string functionName, int minParams, int maxParams, CalcEngineFunction fn, FunctionFlags flags, int lambdaParameter, AllowRange allowRanges, params int[] markedParams)
        {
            _func.Add(functionName, new FunctionDefinition(minParams, maxParams, fn, flags, allowRanges, markedParams) { LambdaParameter = lambdaParameter });
        }

        /// <summary>
        /// Set how registered functions read the items of an array of references.
        /// </summary>
        public void ReadReferenceItems(ReferenceItems items, params ReadOnlySpan<string> functionNames)
        {
            foreach (var name in functionNames)
                _func[name].ReferenceItems = items;
        }

        /// <summary>
        /// Set the registered functions with <see cref="FunctionDefinition.IgnoresLastReferenceItems"/>.
        /// </summary>
        public void IgnoreLastReferenceItems(params ReadOnlySpan<string> functionNames)
        {
            foreach (var name in functionNames)
                _func[name].IgnoresLastReferenceItems = true;
        }

        /// <summary>
        /// Set how registered functions read the arrays that are items of an array.
        /// </summary>
        public void ReadNestedArrays(NestedArrayItems items, params ReadOnlySpan<string> functionNames)
        {
            foreach (var name in functionNames)
                _func[name].NestedArrayItems = items;
        }

        /// <summary>
        /// Set the registered functions with <see cref="FunctionDefinition.UsesFirstValueOfGroup"/>.
        /// </summary>
        public void UseFirstValueOfGroup(params ReadOnlySpan<string> functionNames)
        {
            foreach (var name in functionNames)
                _func[name].UsesFirstValueOfGroup = true;
        }

        /// <summary>
        /// Set how a registered function reads the items of an array of references in some parameters.
        /// </summary>
        /// <param name="functionName">The name of the function.</param>
        /// <param name="items">How the function reads the items.</param>
        /// <param name="first">The index of the first parameter with this rule.</param>
        /// <param name="last">The index of the last parameter with this rule.</param>
        public void ReadReferenceItems(string functionName, ReferenceItems items, int first, int last = int.MaxValue)
        {
            var function = _func[functionName];
            function.ReferenceItems = items;
            function.FirstReferenceItems = first;
            function.LastReferenceItems = last;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.RefusesRanges"/> for functions of the former Analysis ToolPak. The functions
        /// also refuse a range of sheets.
        /// </summary>
        public void RefuseRanges(params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].RefusesRanges = true;

            RefuseSheetRanges(XLError.IncompatibleValue, functionNames);
        }

        /// <summary>
        /// Refuse ranges as <see cref="RefuseRanges"/> does, but not in one parameter.
        /// </summary>
        public void RefuseRangesExcept(int intersectedParameter, params ReadOnlySpan<string> functionNames)
        {
            RefuseRanges(functionNames);
            foreach (var functionName in functionNames)
                _func[functionName].IntersectedParameter = intersectedParameter;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.WholeArrayParameter"/> for functions.
        /// </summary>
        public void KeepWholeArray(int parameter, params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].WholeArrayParameter = parameter;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.HasOneResultForOperator"/> for functions.
        /// </summary>
        public void UseOneResultForOperator(params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].HasOneResultForOperator = true;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.ArgumentSelector"/> for a function.
        /// </summary>
        public void EvaluateOnlySelectedArgument(string functionName, Func<CalcContext, ScalarValue, int> selector) =>
            _func[functionName].ArgumentSelector = selector;

        /// <summary>
        /// Set <see cref="FunctionDefinition.HasAllCellsForOperator"/> for functions.
        /// </summary>
        public void UseAllCellsForOperator(params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].HasAllCellsForOperator = true;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.IntersectsArgument"/> for a function.
        /// </summary>
        public void KeepFirstResult(string functionName) => _func[functionName].IntersectsArgument = true;

        /// <summary>
        /// Set <see cref="FunctionDefinition.UsesFirstLookupValue"/> for functions.
        /// </summary>
        public void UseFirstLookupValue(params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].UsesFirstLookupValue = true;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.IntersectedRangeParameter"/> for a function.
        /// </summary>
        public void IntersectRange(int parameter, string functionName) => _func[functionName].IntersectedRangeParameter = parameter;

        /// <summary>
        /// Set <see cref="FunctionDefinition.IntersectsInNormalFormula"/> for a function.
        /// </summary>
        public void IntersectInNormalFormula(string functionName) => _func[functionName].IntersectsInNormalFormula = true;

        /// <summary>
        /// Set <see cref="FunctionDefinition.SheetRangeError"/> for functions.
        /// </summary>
        public void RefuseSheetRanges(XLError error, params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].SheetRangeError = error;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.HasValueErrorForSheetRangeResult"/> for a function.
        /// </summary>
        public void UseValueErrorForSheetRangeResult(string functionName) => _func[functionName].HasValueErrorForSheetRangeResult = true;

        /// <summary>
        /// Set <see cref="FunctionDefinition.ReadsAllReferences"/> for functions.
        /// </summary>
        public void ReadAllReferences(params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].ReadsAllReferences = true;
        }

        /// <summary>
        /// Set <see cref="FunctionDefinition.RefusesExternalReferences"/> for functions.
        /// </summary>
        public void RefuseExternalReferences(params ReadOnlySpan<string> functionNames)
        {
            foreach (var functionName in functionNames)
                _func[functionName].RefusesExternalReferences = true;
        }

        public bool TryGetFunc(string name, out int paramMin, out int paramMax)
        {
            if (_func.TryGetValue(name, out var func))
            {
                paramMin = func.MinParams;
                paramMax = func.MaxParams;
                return true;
            }

            paramMin = -1;
            paramMax = -1;
            return false;
        }
    }
}
