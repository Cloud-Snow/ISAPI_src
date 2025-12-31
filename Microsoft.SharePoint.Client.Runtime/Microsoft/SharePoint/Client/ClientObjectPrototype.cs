using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

public class ClientObjectPrototype
{
	private ClientQueryInternal m_query;

	private bool m_childItem;

	private Dictionary<string, ClientObjectPrototype> m_subObjectPrototypes;

	private Dictionary<string, ClientObjectPrototype> m_subObjectCollectionProperties;

	internal ClientQueryInternal Query => m_query;

	internal bool ChildItemPrototype => m_childItem;

	internal ClientObjectPrototype(ClientQueryInternal query, bool childItem)
	{
		m_query = query;
		m_childItem = childItem;
	}

	public void Retrieve()
	{
		if (m_childItem)
		{
			Query.ChildItemQuery.SelectAllProperties();
		}
		else
		{
			Query.SelectAllProperties();
		}
	}

	public void Retrieve(params string[] propertyNames)
	{
		if (m_childItem)
		{
			foreach (string propertyName in propertyNames)
			{
				Query.ChildItemQuery.Select(propertyName);
			}
		}
		else
		{
			foreach (string propertyName2 in propertyNames)
			{
				Query.Select(propertyName2);
			}
		}
	}

	/// <typeparam name="PropertyType"></typeparam>
	public ClientObjectPrototype<PropertyType> RetrieveObject<PropertyType>(string propertyName)
	{
		if (m_subObjectPrototypes == null)
		{
			m_subObjectPrototypes = new Dictionary<string, ClientObjectPrototype>();
		}
		ClientObjectPrototype<PropertyType> clientObjectPrototype = null;
		ClientObjectPrototype value = null;
		if (m_subObjectPrototypes.TryGetValue(propertyName, out value))
		{
			return (ClientObjectPrototype<PropertyType>)value;
		}
		bool flag = false;
		ClientQueryInternal clientQueryInternal = ((!m_childItem) ? m_query.GetSubQuery(propertyName) : m_query.ChildItemQuery.GetSubQuery(propertyName));
		if (clientQueryInternal == null)
		{
			clientQueryInternal = new ClientQueryInternal(null, propertyName, subQuery: true, m_query);
			flag = true;
		}
		clientObjectPrototype = new ClientObjectPrototype<PropertyType>(clientQueryInternal, childItem: false);
		if (flag)
		{
			if (m_childItem)
			{
				m_query.ChildItemQuery.SelectSubQuery(clientQueryInternal);
			}
			else
			{
				m_query.SelectSubQuery(clientQueryInternal);
			}
		}
		m_subObjectPrototypes[propertyName] = clientObjectPrototype;
		return clientObjectPrototype;
	}

	/// <typeparam name="ItemType"></typeparam>
	public ClientObjectCollectionPrototype<ItemType> RetrieveCollectionObject<ItemType>(string propertyName)
	{
		if (m_subObjectCollectionProperties == null)
		{
			m_subObjectCollectionProperties = new Dictionary<string, ClientObjectPrototype>();
		}
		ClientObjectCollectionPrototype<ItemType> clientObjectCollectionPrototype = null;
		ClientObjectPrototype value = null;
		if (m_subObjectCollectionProperties.TryGetValue(propertyName, out value))
		{
			return (ClientObjectCollectionPrototype<ItemType>)value;
		}
		bool flag = false;
		ClientQueryInternal clientQueryInternal = ((!m_childItem) ? m_query.GetSubQuery(propertyName) : m_query.ChildItemQuery.GetSubQuery(propertyName));
		if (clientQueryInternal == null)
		{
			clientQueryInternal = new ClientQueryInternal(null, propertyName, subQuery: true, m_query);
			flag = true;
		}
		clientObjectCollectionPrototype = new ClientObjectCollectionPrototype<ItemType>(clientQueryInternal, childItem: false);
		if (flag)
		{
			if (m_childItem)
			{
				m_query.ChildItemQuery.SelectSubQuery(clientQueryInternal);
			}
			else
			{
				m_query.SelectSubQuery(clientQueryInternal);
			}
		}
		m_subObjectCollectionProperties[propertyName] = clientObjectCollectionPrototype;
		return clientObjectCollectionPrototype;
	}
}
/// <typeparam name="T"></typeparam>
public class ClientObjectPrototype<T> : ClientObjectPrototype
{
	internal ClientObjectPrototype(ClientQueryInternal query, bool childItem)
		: base(query, childItem)
	{
	}
}
