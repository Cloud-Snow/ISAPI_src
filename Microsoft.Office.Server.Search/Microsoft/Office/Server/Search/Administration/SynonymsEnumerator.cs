using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Supports iterating over a <see cref="T:Microsoft.Office.Server.Search.Administration.SynonymCollection" /> and reading its individual <see cref="T:Microsoft.Office.Server.Search.Administration.Synonym" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SynonymsEnumerator : IEnumerator
{
	private SynonymCollection synonyms;

	private Dictionary<string, Synonym>.Enumerator enumerator;

	object IEnumerator.Current => enumerator.Current.Value;

	/// <summary>Gets the current element in the collection.</summary>
	/// <returns>The current <see cref="T:Microsoft.Office.Server.Search.Administration.Synonym" /> in the collection.</returns>
	public Synonym Current => enumerator.Current.Value;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.SynonymEnumerator" /> class.</summary>
	/// <param name="synonyms">The <see cref="T:Microsoft.Office.Server.Search.Administration.SynonymCollection" /> through which to iterate.</param>
	public SynonymsEnumerator(SynonymCollection synonyms)
	{
		this.synonyms = synonyms;
		enumerator = this.synonyms.GetEnumeratorInternal();
	}

	/// <summary>Advances the enumerator to the next element of the collection.</summary>
	/// <returns>true if the enumerator is successfully advanced to the next element; otherwise, false if the enumerator is passed the end of the collection.</returns>
	public bool MoveNext()
	{
		return enumerator.MoveNext();
	}

	/// <summary>Sets the enumerator to its initial position, which is before the first element in the collection.</summary>
	public void Reset()
	{
		enumerator = synonyms.GetEnumeratorInternal();
	}
}
