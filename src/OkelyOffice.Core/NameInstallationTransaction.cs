using System;
using System.Collections.Generic;

namespace OkelyOffice.Core
{
    /// <summary>Includes the failing write in rollback, and never reports an unverified restoration as success.</summary>
    public static class NameInstallationTransaction
    {
        public static void Run(IEnumerable<string> names, Action<string> write, Action<string> restore)
        {
            var attempted = new List<string>();
            try
            {
                foreach (string name in names)
                {
                    attempted.Add(name);
                    write(name);
                }
            }
            catch (Exception failure)
            {
                var errors = new List<string>();
                for (int i = attempted.Count - 1; i >= 0; i--)
                {
                    try { restore(attempted[i]); }
                    catch (Exception ex) { errors.Add(attempted[i] + ": " + ex.Message); }
                }
                throw new InvalidOperationException(errors.Count == 0
                    ? "Installation failed; previous definitions were restored and verified. " + failure.Message
                    : "Installation failed; restoration could not be verified: " + string.Join("; ", errors), failure);
            }
        }
    }
}
