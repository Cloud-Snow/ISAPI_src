using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>An enumerated list of options that are used to control settings that relate to default content types and content type views.</summary>
[ClientCallableType(Name = "AddFieldOptions", ServerTypeId = "{2b6ef6c5-00b4-48ef-bc7c-2db4eb650057}")]
[Flags]
[SubsetCallableType]
public enum SPAddFieldOptions
{
	/// <summary>Set to a constant decimal value of 0. Used to specify whether a new field must not be added to any other content type. (Same as <see cref="F:Microsoft.SharePoint.SPAddFieldOptions.AddToDefaultContentType" />.)</summary>
	[ClientCallable(Name = "DefaultValue")]
	Default = 0,
	/// <summary>Set to a constant decimal value of 1. Used to specify whether a new field that is added to the list must also be added to the default content type in the site collection.</summary>
	AddToDefaultContentType = 1,
	/// <summary>Set to a constant decimal value of 2. Used to specify whether a new field must not be added to any other content type.</summary>
	AddToNoContentType = 2,
	/// <summary>Set to a constant decimal value of 4. Used to specify whether a new field that is added to the specified list must also be added to all content types in the site collection.</summary>
	AddToAllContentTypes = 4,
	/// <summary>Set to a constant decimal value of 8. Used to add an internal field name hint for the purpose of avoiding possible database locking or field renaming operations.</summary>
	AddFieldInternalNameHint = 8,
	/// <summary>Set to a constant decimal value of 16. Used to specify whether a new field that is added to the specified list must also be added to the default list view.</summary>
	AddFieldToDefaultView = 0x10,
	/// <summary>Set to a constant decimal value of 32. Used to confirm that no other field has the same display name.</summary>
	AddFieldCheckDisplayName = 0x20
}
