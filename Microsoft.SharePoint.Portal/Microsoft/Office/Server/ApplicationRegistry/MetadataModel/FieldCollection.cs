using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a collection of fields returned by a business application.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class FieldCollection : List<Field>
{
	/// <summary>Creates a field collection.</summary>
	public FieldCollection()
	{
	}

	/// <summary>Creates a field collection with a specified number of fields.</summary>
	/// <param name="capacity">The number of fields in the collection.</param>
	public FieldCollection(int capacity)
		: base(capacity)
	{
	}
}
