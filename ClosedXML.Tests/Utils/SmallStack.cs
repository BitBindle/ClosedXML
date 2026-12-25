using System;
using System.Runtime.CompilerServices;
using System.Threading;

namespace ClosedXML.Tests.Utils
{
    /// <summary>
    /// Runs code in a new thread with a small or a large stack. The stack size of a <see cref="Thread"/> is not sufficient for a
    /// small stack. On Linux, a new thread can get the memory of an old thread, and its stack can have four times the size.
    /// </summary>
    internal static class SmallStack
    {
        /// <summary>
        /// The number of calls of <see cref="RunAtDepth"/> between the start of the code and the limit of
        /// <see cref="RuntimeHelpers.TryEnsureSufficientExecutionStack"/>. They need about 100 KB.
        /// </summary>
        private const int RemainingCalls = 3000;

        /// <summary>
        /// Run the <paramref name="action"/> with a stack that is too small for a formula with many levels.
        /// </summary>
        /// <returns>The exception of the <paramref name="action"/>, or null.</returns>
        internal static Exception Run(Action action)
        {
            return RunInThread(() => RunAtDepth(RunAtDepth(int.MaxValue, null) - RemainingCalls, action), 256 * 1024);
        }

        /// <summary>
        /// Run the <paramref name="action"/> with a stack that is sufficient for a formula with many levels.
        /// </summary>
        /// <returns>The exception of the <paramref name="action"/>, or null.</returns>
        internal static Exception RunWithLargeStack(Action action) => RunInThread(action, 64 * 1024 * 1024);

        private static Exception RunInThread(Action action, int maxStackSize)
        {
            Exception exception = null;
            var thread = new Thread(
                () =>
                {
                    try
                    {
                        action();
                    }
                    catch (Exception e)
                    {
                        exception = e;
                    }
                },
                maxStackSize);
            thread.Start();
            thread.Join();
            return exception;
        }

        /// <summary>
        /// Call the method again, until the <paramref name="depth"/> is zero or the stack has its limit. Then run the
        /// <paramref name="action"/>. The measurement and the run use the same method, so each call needs the same size of the stack.
        /// </summary>
        /// <returns>The number of calls.</returns>
        [MethodImpl(MethodImplOptions.NoInlining | MethodImplOptions.NoOptimization)]
        private static int RunAtDepth(int depth, Action action)
        {
            if (depth > 0 && RuntimeHelpers.TryEnsureSufficientExecutionStack())
                return RunAtDepth(depth - 1, action) + 1;

            action?.Invoke();
            return 0;
        }
    }
}
