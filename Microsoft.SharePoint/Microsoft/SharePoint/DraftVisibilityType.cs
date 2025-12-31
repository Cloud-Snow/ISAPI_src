using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the kind of user who can view the minor version of a document draft. </summary>
[ClientCallableType]
[SubsetCallableType]
public enum DraftVisibilityType
{
	/// <summary>Reader. Value = 0.</summary>
	Reader,
	/// <summary>Author. Value = 1.</summary>
	Author,
	/// <summary>Approver. Value = 2. </summary>
	Approver
}
