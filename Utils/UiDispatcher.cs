using System;
using System.Threading;
using System.Windows.Forms;

namespace my_addin.Utils
{
    public static class UiDispatcher
    {
        public static SynchronizationContext Context { get; private set; }

        public static void Initialize()
        {
            // Capture the WinForms UI context. Call this on the main UI thread at startup.
            Context = SynchronizationContext.Current ?? new WindowsFormsSynchronizationContext();
        }

        public static void Run(Action action)
        {
            var ctx = Context;
            if (ctx == null)
            {
                // Fallback: run inline (best effort)
                action();
                return;
            }
            // Post is non-blocking; if you need blocking use Send (not recommended in add-ins)
            ctx.Post(_ => {
                try { action(); } catch { /* swallow to avoid crashing Office */ }
            }, null);
        }
    }
}
