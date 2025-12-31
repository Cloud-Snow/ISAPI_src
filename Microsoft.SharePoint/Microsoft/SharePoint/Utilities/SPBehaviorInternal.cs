namespace Microsoft.SharePoint.Utilities;

/// <summary>For methods whose behavior has changed between Windows SharePoint Services 2.0 and Windows SharePoint Services 3.0, this class specifies which behavior to use.</summary>
public enum SPBehaviorInternal
{
	/// <summary>Use Windows SharePoint Services 2.0 behavior.</summary>
	Version2,
	/// <summary>Use Windows SharePoint Services 3.0 behavior.</summary>
	Version3
}
