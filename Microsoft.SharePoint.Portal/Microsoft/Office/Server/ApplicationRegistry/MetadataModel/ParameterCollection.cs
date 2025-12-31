using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a collection of Parameter objects.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ParameterCollection : List<Parameter>
{
	public ParameterCollection()
	{
	}

	/// <param name="capacity">The size of the parameter collection.</param>
	public ParameterCollection(int capacity)
		: base(capacity)
	{
	}
}
