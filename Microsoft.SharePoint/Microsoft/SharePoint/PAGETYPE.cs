using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of a form.</summary>
[ClientCallableType(Name = "PageType")]
[SubsetCallableType]
public enum PAGETYPE
{
	/// <summary>Not used. Value= -1.</summary>
	[ClientCallable(Name = "Invalid")]
	PAGE_INVALID = -1,
	/// <summary>Default view. Value=0.</summary>
	[ClientCallable(Name = "DefaultView")]
	PAGE_DEFAULTVIEW,
	/// <summary>Normal view. Value=1.</summary>
	[ClientCallable(Name = "NormalView")]
	PAGE_NORMALVIEW,
	/// <summary>File dialog box view. Value=2.</summary>
	[ClientCallable(Name = "DialogView")]
	PAGE_DIALOGVIEW,
	/// <summary>View, including both default view and normal view. Value=3.</summary>
	[ClientCallable(Name = "View")]
	PAGE_VIEW,
	/// <summary>Display form for list items. Value=4.</summary>
	[ClientCallable(Name = "DisplayForm")]
	PAGE_DISPLAYFORM,
	/// <summary>Display form for a file dialog box. Value=5.</summary>
	[ClientCallable(Name = "DisplayFormDialog")]
	PAGE_DISPLAYFORMDIALOG,
	/// <summary>Edit form for list items. Value=6.</summary>
	[ClientCallable(Name = "EditForm")]
	PAGE_EDITFORM,
	/// <summary>Edit form for a file dialog box. Value=7.</summary>
	[ClientCallable(Name = "EditFormDialog")]
	PAGE_EDITFORMDIALOG,
	/// <summary>New form for list items. Value=8.</summary>
	[ClientCallable(Name = "NewForm")]
	PAGE_NEWFORM,
	/// <summary>New form for a file dialog box. Value=9.</summary>
	[ClientCallable(Name = "NewFormDialog")]
	PAGE_NEWFORMDIALOG,
	/// <summary>Solution form. Value=10.</summary>
	[ClientCallable(Name = "SolutionForm")]
	PAGE_SOLUTIONFORM,
	/// <summary>Not used. Value=11.</summary>
	PAGE_MAXITEMS
}
