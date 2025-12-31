using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines a collection of associations in which each item has source and destination identities.</summary>
public interface IAssociatedIdSetEnumerator : IEnumerator<IAssociatedIdSet>, IDisposable, IEnumerator
{
	/// <summary>Gets the association between two external content types.</summary>
	/// <returns>The association between two external content types.</returns>
	IAssociation Association { get; }
}
