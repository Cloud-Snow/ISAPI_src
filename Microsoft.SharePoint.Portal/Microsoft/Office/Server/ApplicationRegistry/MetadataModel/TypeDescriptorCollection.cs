using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a TypeDescriptor collection.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TypeDescriptorCollection : List<TypeDescriptor>
{
	public TypeDescriptorCollection()
	{
	}

	/// <param name="capacity">The size of the TypeDescriptor collection.</param>
	public TypeDescriptorCollection(int capacity)
		: base(capacity)
	{
	}
}
