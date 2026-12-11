internal static class ProductVersion
{
    internal const string DisplayVersion = "1.0.0";
    internal const string FileVersion = DisplayVersion + ".0";

    // COM registration and installer cleanup use a build number that keeps
    // increasing when the public version is reset.
    internal const string PayloadVersion = "1.3.8";
    internal const string AssemblyVersion = PayloadVersion + ".0";
}
