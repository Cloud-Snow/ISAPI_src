using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Supports iterating over a <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRuleCollection" /> object and reading its individual <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRule" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeRulesEnumerator : IEnumerator
{
	private ScopeRuleCollection rules;

	private IEnumerator<KeyValuePair<int, ScopeRule>> enumerator;

	object IEnumerator.Current => enumerator.Current.Value;

	/// <summary>Gets the current element in the collection.</summary>
	/// <returns>The current <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRule" /> object in the collection.</returns>
	public ScopeRule Current => enumerator.Current.Value;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRulesEnumerator" /> class.</summary>
	/// <param name="rules">The <see cref="T:Microsoft.Office.Server.Search.Administration.ScopeRule" /> object through which to iterate.</param>
	public ScopeRulesEnumerator(ScopeRuleCollection rules)
	{
		this.rules = rules;
		enumerator = this.rules.GetEnumeratorInternal();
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
		enumerator = rules.GetEnumeratorInternal();
	}
}
