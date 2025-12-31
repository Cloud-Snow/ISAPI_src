using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Supports iterating over a <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeCollection" /> object and reading its individual <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeDisplayGroupEnumerator : IEnumerator
{
	private ScopeDisplayGroup displayGroup;

	private IEnumerator<int> enumerator;

	object IEnumerator.Current => displayGroup.parentScopes.AllScopes[enumerator.Current];

	/// <summary>Gets the current element in the collection.</summary>
	/// <returns>The current <see cref="T:Microsoft.Office.Server.Search.Administration.Scope" /> object in the collection.</returns>
	public Scope Current => displayGroup.parentScopes.AllScopes[enumerator.Current];

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroupEnumerator" /> class.</summary>
	/// <param name="displayGroup">The <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeDisplayGroup" /> object through which to iterate.</param>
	public ScopeDisplayGroupEnumerator(ScopeDisplayGroup displayGroup)
	{
		this.displayGroup = displayGroup;
		enumerator = this.displayGroup.GetEnumeratorInternal();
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
		enumerator = displayGroup.GetEnumeratorInternal();
	}
}
