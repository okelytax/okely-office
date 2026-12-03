using System;

namespace OkelyOffice.Core
{
    /// <summary>
    /// Neutral build and release metadata shared across all Okely Office desktop hosts.
    /// </summary>
    public static class BuildMetadata
    {
        public const string ProductName = "Okely Office";
        public const string Version = "1.0.0";
        public const string BuildDate = "2026-12-03";
        public const string BuildTimestamp = "2026-12-03 (Australia/Perth; time not recorded)";

        public static string FormatIndicatorLabel(string prefix = "Build")
        {
            return $"{prefix} {Version} ({BuildDate})";
        }

        public static string FormatBuildInfoText(string hostName, string supportedVersions)
        {
            return string.Join(Environment.NewLine, new[]
            {
                $"{ProductName} {Version}",
                $"Build date: {BuildDate}",
                $"Build timestamp: {BuildTimestamp}",
                $"Host: {hostName}",
                $"Supported versions: {supportedVersions}",
                "Architecture: Native per-user .NET Framework 4.8 COM Add-in (AnyCPU, x64/x86)"
            });
        }
    }
}
