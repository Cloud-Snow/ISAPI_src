namespace Microsoft.SharePoint.Client;

/// <typeparam name="ItemType"></typeparam>
public class ClientObjectCollectionPrototype<ItemType> : ClientObjectPrototype
{
	private ClientObjectPrototype<ItemType> m_itemQuery;

	internal ClientObjectCollectionPrototype(ClientQueryInternal query, bool childItem)
		: base(query, childItem)
	{
	}

	public ClientObjectPrototype<ItemType> RetrieveItems()
	{
		if (m_itemQuery == null)
		{
			m_itemQuery = new ClientObjectPrototype<ItemType>(base.Query, childItem: true);
		}
		return m_itemQuery;
	}
}
