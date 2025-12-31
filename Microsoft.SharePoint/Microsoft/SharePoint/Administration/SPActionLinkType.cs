namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies the type of action provided for a service that is displayed on the Services on Server page within the SharePoint Central Administration Web site.</summary>
public enum SPActionLinkType
{
	/// <summary>Display descriptive text but no link.</summary>
	None,
	/// <summary>Hide both the link and descriptive text.</summary>
	Hidden,
	/// <summary>Post back and attempt to invoke the object model.</summary>
	ObjectModel,
	/// <summary>Display both the link and descriptive text for redirection to a page in the user interface.</summary>
	UserInterface
}
