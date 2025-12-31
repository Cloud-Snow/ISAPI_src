namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies the status of a virtual server relative to a deployment of Windows SharePoint Services.</summary>
public enum SPVirtualServerState
{
	/// <summary>Specifies that the server is ready.</summary>
	Ready = 1,
	/// <summary>Specifies that the server needs to be extended.</summary>
	NeedExtend = 2,
	/// <summary>Specifies that the server needs to be upgraded.</summary>
	NeedUpgrade = 4,
	/// <summary>Specifies that the server cannot be managed through Windows SharePoint Services.</summary>
	NotAdministrable = 8,
	/// <summary>Specifies that the server does not use a Microsoft Windows NT file system.</summary>
	NotNTFS = 0x10
}
