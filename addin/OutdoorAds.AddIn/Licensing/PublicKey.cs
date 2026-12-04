namespace OutdoorAds.AddIn.Licensing
{
    /// <summary>
    /// RSA PUBLIC key (XML) used to verify license files.
    /// Generate a key pair with tools/LicenseGen ("keygen") and paste the public XML here.
    /// NEVER commit or ship the private key.
    /// </summary>
    internal static class PublicKey
    {
        public const string Xml = "REPLACE_WITH_PUBLIC_KEY_XML";
    }
}
