using System.Collections;
using System.Collections.Generic;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Defines methods to handle access control entries in the Business Data Catalog.</summary>
public interface IAccessControlList : IEnumerable<IAccessControlEntry>, IEnumerable
{
	/// <summary>Removes all access control entries from the access control list (ACL).</summary>
	void Clear();

	/// <summary>Appends an access control entry to the access control list (ACL).</summary>
	/// <param name="ace">The access control entry given to this ACL.</param>
	void Add(IAccessControlEntry ace);

	/// <summary>Determines whether the current client context has the specified rights in the Business Data Catalog.</summary>
	/// <returns>true if the client context has the specified rights; otherwise, false. </returns>
	/// <param name="rightsMask">The rights for which to check access.</param>
	bool AccessCheck(BdcRights rightsMask);

	/// <summary>Creates a shallow copy of the current object.</summary>
	/// <returns>A copy of the access control list (ACL).</returns>
	IAccessControlList Clone();
}
