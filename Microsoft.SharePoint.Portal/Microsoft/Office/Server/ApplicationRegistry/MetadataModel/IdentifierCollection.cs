using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a collection of identifiers associated with an entity.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class IdentifierCollection : List<Identifier>
{
	/// <summary>Creates an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.IdentifierCollection" /> object.</summary>
	public IdentifierCollection()
	{
	}

	/// <summary>Creates an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.IdentifierCollection" /> object with a specified number of identifiers.</summary>
	/// <param name="capacity">The count of the identifiers in the collection.</param>
	public IdentifierCollection(int capacity)
		: base(capacity)
	{
	}
}
