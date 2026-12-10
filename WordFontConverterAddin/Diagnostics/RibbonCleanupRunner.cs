using System;

namespace WordFontConverterAddin.Diagnostics
{
    internal static class RibbonCleanupRunner
    {
        internal static void RunSafely(params Action[] cleanupActions)
        {
            if (cleanupActions == null)
                return;

            for (int i = 0; i < cleanupActions.Length; i++)
            {
                Action action = cleanupActions[i];
                if (action == null)
                    continue;

                try
                {
                    action();
                }
                catch
                {
                }
            }
        }

        internal static void RestoreIfChanged(bool changed, Action restoreAction)
        {
            if (!changed || restoreAction == null)
                return;

            try
            {
                restoreAction();
            }
            catch
            {
            }
        }
    }
}
