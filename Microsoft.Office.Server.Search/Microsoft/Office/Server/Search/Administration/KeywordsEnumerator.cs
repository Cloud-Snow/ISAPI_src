using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Supports iterating over a <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordCollection" /> and reading its individual <see cref="T:Microsoft.Office.Server.Search.Administration.Keyword" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class KeywordsEnumerator : IEnumerator
{
	private KeywordCollection specialTerms;

	private Dictionary<string, Keyword>.Enumerator enumerator;

	object IEnumerator.Current => enumerator.Current.Value;

	/// <summary>Gets the current element in the collection.</summary>
	/// <returns>The current <see cref="T:Microsoft.Office.Server.Search.Administration.Keyword" /> object in the collection.</returns>
	public Keyword Current => enumerator.Current.Value;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordsEnumerator" /> class.</summary>
	/// <param name="specialTerms">The <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordCollection" /> through which to iterate.</param>
	public KeywordsEnumerator(KeywordCollection specialTerms)
	{
		this.specialTerms = specialTerms;
		enumerator = this.specialTerms.GetEnumeratorInternal();
	}

	/// <summary>Advances the enumerator to the next element of the collection.</summary>
	/// <returns>true if the enumerator successfully advances to the next element; otherwise, false if the enumerator is passed to the end of the collection.</returns>
	public bool MoveNext()
	{
		return enumerator.MoveNext();
	}

	/// <summary>Sets the enumerator to its initial position, which is before the first element in the collection.</summary>
	public void Reset()
	{
		enumerator = specialTerms.GetEnumeratorInternal();
	}
}
