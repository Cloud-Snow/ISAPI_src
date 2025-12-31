using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Supports iterating over a <see cref="T:Microsoft.Office.Server.Search.Administration.BestBetCollection" /> and reading its individual <see cref="T:Microsoft.Office.Server.Search.Administration.BestBet" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class BestBetsEnumerator : IEnumerator
{
	private BestBetCollection bestBets;

	private Dictionary<System.Uri, BestBet>.Enumerator enumerator;

	object IEnumerator.Current => enumerator.Current.Value;

	/// <summary>Gets the current element in the collection.</summary>
	/// <returns>The current <see cref="T:Microsoft.Office.Server.Search.Administration.BestBet" /> in the collection.</returns>
	public BestBet Current => enumerator.Current.Value;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.BestBetsEnumerator" /> class.</summary>
	/// <param name="bestBets">The <see cref="T:Microsoft.Office.Server.Search.Administration.BestBetCollection" /> through which to iterate.</param>
	public BestBetsEnumerator(BestBetCollection bestBets)
	{
		this.bestBets = bestBets;
		enumerator = this.bestBets.GetEnumeratorInternal();
	}

	/// <summary>Advances the enumerator to the next element of the collection.</summary>
	/// <returns>true if the enumerator was successfully advanced to the next element; otherwise, false if the enumerator has passed the end of the collection.</returns>
	public bool MoveNext()
	{
		return enumerator.MoveNext();
	}

	/// <summary>Sets the enumerator to its initial position, which is before the first element in the collection.</summary>
	public void Reset()
	{
		enumerator = bestBets.GetEnumeratorInternal();
	}
}
