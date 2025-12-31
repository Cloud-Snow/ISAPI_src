using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the base type for a list. </summary>
[ClientCallableType(Name = "BaseType")]
[SubsetCallableType]
public enum SPBaseType
{
	/// <summary>No base type specified.</summary>
	[ClientCallable(Name = "None")]
	UnspecifiedBaseType = -1,
	/// <summary>Generic type of list template used for most lists.</summary>
	GenericList,
	/// <summary>Document library.</summary>
	DocumentLibrary,
	/// <summary>Unused.</summary>
	Unused,
	/// <summary>Discussion board. </summary>
	DiscussionBoard,
	/// <summary>Survey list.</summary>
	Survey,
	/// <summary>Issue-tracking list.</summary>
	Issue
}
