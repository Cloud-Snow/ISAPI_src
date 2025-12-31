using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Supports iterating over a <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroupsCollection" /> object and reading its individual <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeDisplayGroupsEnumerator : IEnumerator
{
	private ScopeDisplayGroupCollection displayGroups;

	private IEnumerator<KeyValuePair<int, ScopeDisplayGroup>> enumerator;

	object IEnumerator.Current => enumerator.Current.Value;

	/// <summary>Gets the current element in the collection.</summary>
	/// <returns>The current <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> object in the collection.</returns>
	public ScopeDisplayGroup Current => enumerator.Current.Value;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroupsEnumerator" /> class.</summary>
	/// <param name="displayGroups">The <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroupCollection" /> object through which to iterate.</param>
	public ScopeDisplayGroupsEnumerator(ScopeDisplayGroupCollection displayGroups)
	{
		this.displayGroups = displayGroups;
		enumerator = this.displayGroups.GetEnumeratorInternal();
	}

	/// <summary>Advances the enumerator to the next element of the collection.</summary>
	/// <returns>true if the enumerator is successfully advanced to the next element; otherwise, false if the enumerator is passed to the end of the collection.</returns>
	public bool MoveNext()
	{
		return enumerator.MoveNext();
	}

	/// <summary>Sets the enumerator to its initial position, which is before the first element in the collection.</summary>
	public void Reset()
	{
		enumerator = displayGroups.GetEnumeratorInternal();
	}
}
