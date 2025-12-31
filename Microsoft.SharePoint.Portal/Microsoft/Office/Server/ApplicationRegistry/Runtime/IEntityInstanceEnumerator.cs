using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Wraps a native object returned by the back-end that represents a collection or a stream as entity instances and supports a single iteration over the entity instance collection.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public interface IEntityInstanceEnumerator : IEnumerator<IEntityInstance>, IDisposable, IEnumerator
{
	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.SharedEntityState" /> object for the entity instances in the enumerator. </summary>
	/// <returns>The SharedEntityState object that represents the shared entity state information for the entity instances in the enumerator.</returns>
	SharedEntityState SharedEntityState { get; }

	/// <summary>Closes the enumerator.</summary>
	void Close();
}
