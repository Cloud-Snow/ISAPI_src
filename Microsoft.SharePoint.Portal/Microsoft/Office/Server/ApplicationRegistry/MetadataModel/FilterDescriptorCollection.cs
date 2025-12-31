using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a collection of filters associated with an entity.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class FilterDescriptorCollection : List<FilterDescriptor>
{
	/// <summary>Creates a filter collection.</summary>
	public FilterDescriptorCollection()
	{
	}

	/// <summary>Creates a filter collection with the specified number of filters.</summary>
	/// <param name="capacity">The count of the filters in the collection.</param>
	public FilterDescriptorCollection(int capacity)
		: base(capacity)
	{
	}
}
