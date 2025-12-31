namespace Microsoft.SharePoint;

/// <summary>Specifies the type of file dialog box or form for a document library.</summary>
public enum WffRequestType
{
	/// <summary>Specifies the Open dialog box.</summary>
	Open,
	/// <summary>Specifies the Save dialog box.</summary>
	Save,
	/// <summary>Specifies the Web File Properties form used for editing document properties.</summary>
	SaveForm,
	/// <summary>Specifies the Web File Properties form when used as a pop-up window.</summary>
	SaveFormExists
}
