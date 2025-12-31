using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies how options for how to display selections in a choice field.  </summary>
[ClientCallableType(Name = "ChoiceFormatType")]
[SubsetCallableType]
public enum SPChoiceFormatType
{
	/// <summary>Drop-down list box.</summary>
	Dropdown,
	/// <summary>Option buttons.</summary>
	RadioButtons
}
