using System.Collections;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

internal class EnumerableClientObjectCollection<T> : IEnumerable<T>, IEnumerable
{
	private ClientObjectCollection<T> m_collection;

	public EnumerableClientObjectCollection(ClientObjectCollection<T> collection)
	{
		m_collection = collection;
	}

	public IEnumerator<T> GetEnumerator()
	{
		return m_collection.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}
}
