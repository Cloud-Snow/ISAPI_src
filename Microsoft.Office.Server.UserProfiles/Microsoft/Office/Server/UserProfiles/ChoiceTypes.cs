namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents whether a user profile property uses a choice list and if so, describes the type of support.</summary>
public enum ChoiceTypes
{
	/// <summary>Property does not use a choice list.</summary>
	Off,
	/// <summary>The property is not using a choice list currently, but an administrator can turn on that feature in the future.</summary>
	None,
	/// <summary>Property uses a choice list and users can add items to the choice list.</summary>
	Open,
	/// <summary>Property uses a choice list but users cannot edit the choices. The administrator is in full control of the choices for the property.</summary>
	Closed
}
