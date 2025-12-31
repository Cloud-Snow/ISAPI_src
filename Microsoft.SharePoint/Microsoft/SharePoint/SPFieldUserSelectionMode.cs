using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the selection mode for creating or editing column values.</summary>
[ClientCallableType(Name = "FieldUserSelectionMode", ServerTypeId = "{8A8096E8-E1D2-46f7-9851-6C47C5DA92BB}")]
[SubsetCallableType]
public enum SPFieldUserSelectionMode
{
	/// <summary>Specifies that only inidividual users can be selected.</summary>
	PeopleOnly,
	/// <summary>Specifies that both individuals and groups can be selected.</summary>
	PeopleAndGroups
}
