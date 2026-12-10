using System;
using System.Collections.Generic;
using NUnit.Framework;
using WordFontConverterAddin.Diagnostics;

namespace WordFontConverterAddin.Tests.Diagnostics
{
    [TestFixture]
    public class RibbonCleanupRunnerTests
    {
        [Test]
        public void RestoreIfChanged_WhenUnchanged_DoesNotInvokeRestoreAction()
        {
            bool invoked = false;

            RibbonCleanupRunner.RestoreIfChanged(false, () => invoked = true);

            Assert.That(invoked, Is.False);
        }

        [Test]
        public void RestoreIfChanged_WhenChanged_InvokesRestoreAction()
        {
            bool invoked = false;

            RibbonCleanupRunner.RestoreIfChanged(true, () => invoked = true);

            Assert.That(invoked, Is.True);
        }

        [Test]
        public void RestoreIfChanged_WhenRestoreThrows_SwallowsException()
        {
            Assert.DoesNotThrow(() =>
                RibbonCleanupRunner.RestoreIfChanged(true, () => throw new InvalidOperationException("COM error")));
        }

        [Test]
        public void RunSafely_WhenEarlierActionThrows_StillExecutesAllSubsequentActions()
        {
            var executed = new List<string>();

            RibbonCleanupRunner.RunSafely(
                () =>
                {
                    executed.Add("restore-screen-updating");
                    throw new InvalidOperationException("Simulated COM failure");
                },
                () => executed.Add("restore-status-bar"),
                () =>
                {
                    executed.Add("release-font");
                    throw new InvalidOperationException("Simulated release failure");
                },
                () => executed.Add("release-tables"),
                null,
                () => executed.Add("release-range"));

            Assert.That(
                executed,
                Is.EqualTo(new[]
                {
                    "restore-screen-updating",
                    "restore-status-bar",
                    "release-font",
                    "release-tables",
                    "release-range"
                }));
        }

        [Test]
        public void RunSafely_WithNullArray_DoesNotThrow()
        {
            Assert.DoesNotThrow(() => RibbonCleanupRunner.RunSafely(null));
        }
    }
}
