using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;

namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Represents a read-only collection class for a secure store credential.</summary>
public sealed class SecureStoreCredentialCollection : ReadOnlyCollection<ISecureStoreCredential>, IDisposable
{
	private bool disposed;

	/// <summary>Constructs and initializes the class by using a list of parameters.</summary>
	/// <param name="creds">The list of credential items.</param>
	public SecureStoreCredentialCollection(IList<ISecureStoreCredential> creds)
		: base(creds)
	{
	}

	/// <summary>Disposes the instance of the secure store credential collection.</summary>
	public void Dispose()
	{
		Dispose(disposing: true);
	}

	private void Dispose(bool disposing)
	{
		if (disposed)
		{
			return;
		}
		using (IEnumerator<ISecureStoreCredential> enumerator = GetEnumerator())
		{
			while (enumerator.MoveNext())
			{
				ISecureStoreCredential current = enumerator.Current;
				current.Dispose();
			}
		}
		disposed = true;
	}
}
