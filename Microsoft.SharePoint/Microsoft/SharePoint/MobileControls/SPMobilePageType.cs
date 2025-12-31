namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the major types of SharePoint mobile web pages.</summary>
public enum SPMobilePageType
{
	/// <summary>A mobile home page.</summary>
	HomePage,
	/// <summary>A form for deleting a list item.</summary>
	DeletePage,
	/// <summary>A form for viewing a list.</summary>
	View,
	/// <summary>A form for creating new list items.</summary>
	NewForm,
	/// <summary>A form for editing a list item.</summary>
	EditForm,
	/// <summary>A form for displaying a list item.</summary>
	DispForm,
	/// <summary>An invalid page type.</summary>
	Invalid,
	ErrorPage
}
