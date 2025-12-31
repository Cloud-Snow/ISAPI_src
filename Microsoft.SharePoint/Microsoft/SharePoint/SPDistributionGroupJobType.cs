namespace Microsoft.SharePoint;

/// <summary>Describes a type of asynchronous operation that is performed on distribution groups.</summary>
public enum SPDistributionGroupJobType
{
	/// <summary>Create a distribution group. </summary>
	Create,
	/// <summary>Rename a distribution group. </summary>
	Rename,
	/// <summary>Modify a distribution group. </summary>
	Modify
}
