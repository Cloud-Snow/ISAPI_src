namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class ServerConfiguration
{
	internal string dcName;

	internal string rootDn;

	internal string DcName => dcName;

	internal string RootDn => rootDn;

	internal ServerConfiguration()
	{
	}

	internal ServerConfiguration(string dcName, string rootDn)
	{
		this.dcName = dcName;
		this.rootDn = rootDn;
	}
}
