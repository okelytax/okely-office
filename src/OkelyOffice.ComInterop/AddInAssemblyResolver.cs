using System;
using System.IO;
using System.Reflection;

namespace OkelyOffice.ComInterop
{
    /// <summary>
    /// Ensures sibling OkelyOffice assemblies resolve from the add-in's installation directory
    /// even when hosted inside Office's default AppDomain whose BaseDirectory is Office16.
    /// </summary>
    public static class AddInAssemblyResolver
    {
        private static readonly object Sync = new object();
        private static bool _registered;
        private static string _baseDir;

        public static void Register(Assembly anchorAssembly)
        {
            lock (Sync)
            {
                if (_registered) return;
                _baseDir = Path.GetDirectoryName(anchorAssembly.Location);
                AppDomain.CurrentDomain.AssemblyResolve += OnAssemblyResolve;
                _registered = true;
            }
        }

        private static Assembly OnAssemblyResolve(object sender, ResolveEventArgs args)
        {
            if (string.IsNullOrEmpty(_baseDir)) return null;
            try
            {
                string simpleName = new AssemblyName(args.Name).Name;
                if (string.IsNullOrEmpty(simpleName)) return null;
                string candidate = Path.Combine(_baseDir, simpleName + ".dll");
                if (File.Exists(candidate))
                {
                    return Assembly.LoadFrom(candidate);
                }
            }
            catch
            {
                // Ignore and fall back to default CLR probing
            }
            return null;
        }
    }
}
