using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Provides a list of access control entries, specifying access rights for one or more trustees in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public interface IAccessControlList : IEnumerable<IAccessControlEntry>, IEnumerable
{
	/// <summary>Removes all access control entries from the access control list (ACL). This method cannot be overridden. </summary>
	void Clear();

	/// <summary>Appends an access control entry to the access control list (ACL). This method cannot be overridden. </summary>
	/// <param name="ace">An AccessControlEntry to append to the end of the ACL.</param>
	void Add(IAccessControlEntry ace);

	/// <summary>Determines whether the current client context has the specified rights in the Business Data Catalog.</summary>
	/// <returns>true if the current client context has the specified rights in the Business Data Catalog; otherwise, false.</returns>
	/// <param name="rightsMask">A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Infrastructure.BdcRights" /> object containing the rights you want to check for.</param>
	bool AccessCheck(BdcRights rightsMask);

	/// <summary>Creates a shallow copy of the current object.</summary>
	IAccessControlList Clone();
}
