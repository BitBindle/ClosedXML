using System;
using System.Runtime.CompilerServices;
using System.Threading;

namespace ClosedXML.Tests.Utils
{
    /// <summary>
    /// Runs code with little stack. The stack size of a <see cref="Thread"/> is not sufficient for this. On Linux, a new thread
    /// can get the memory of an old thread, and its stack can have four times the size.
    /// </summary>
    internal static class SmallStack
    {
        /// <summary>
        /// The number of calls of <see cref="RunAtDepth"/> between the start of the code and the limit of
        /// <see cref="RuntimeHelpers.TryEnsureSufficientExecutionStack"/>. They need about 100 KB.
        /// </summary>
        private const int RemainingCalls = 3000;

        /// <summary>
        /// Run the <paramref name="action"/> in a new thread.
        /// </summary>
        /// <returns>The exception of the <paramref name="action"/>, or null.</returns>
        internal static Exception Run(Action action)
        {
            Exception exception = null;
            var thread = new Thread(
                () =>
                {
                    try
                    {
                        RunAtDepth(GetMaxDepth(0) - RemainingCalls, action);
                    }
                    catch (Exception e)
                    {
                        exception = e;
                    }
                },
                256 * 1024);
            thread.Start();
            thread.Join();
            return exception;
        }

        [MethodImpl(MethodImplOptions.NoInlining | MethodImplOptions.NoOptimization)]
        private static int GetMaxDepth(int depth)
        {
            return RuntimeHelpers.TryEnsureSufficientExecutionStack() ? GetMaxDepth(depth + 1) : depth;
        }

        [MethodImpl(MethodImplOptions.NoInlining | MethodImplOptions.NoOptimization)]
        private static void RunAtDepth(int depth, Action action)
        {
            if (depth > 0)
                RunAtDepth(depth - 1, action);
            else
                action();
        }
    }
}
