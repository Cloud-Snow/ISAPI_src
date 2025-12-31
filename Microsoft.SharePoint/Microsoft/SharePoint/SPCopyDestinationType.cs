using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the behavior used for updates of a document to a copy destination.</summary>
[SubsetCallableType]
public enum SPCopyDestinationType
{
	/// <summary>Does not set a destination type.</summary>
	None,
	/// <summary>Displays the copy destination with the update option checked.   </summary>
	Update,
	/// <summary>Displays the copy destination with the update option unchecked.</summary>
	NoUpdate,
	/// <summary>Does not display the copy destination.</summary>
	Ignore
}
