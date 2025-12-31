using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.IEntityInstance" /> objects. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EntityInstanceCollection : List<IEntityInstance>
{
	/// <summary>Creates an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.EntityInstanceCollection" /> object.</summary>
	public EntityInstanceCollection()
	{
	}

	/// <summary>Creates an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.EntityInstanceCollection" /> object of the specified size.</summary>
	/// <param name="capacity">A number representing the size of the collection.</param>
	public EntityInstanceCollection(int capacity)
		: base(capacity)
	{
	}
}
