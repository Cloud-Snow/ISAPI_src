using System;
using System.Collections.Generic;
using System.Linq.Expressions;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal class ClientQueryInternal : ClientAction, IEquatable<ClientQueryInternal>
{
	private ClientQueryInternal m_rootQuery;

	private ClientRuntimeContext m_context;

	private ClientQueryInternal m_childItemQuery;

	private bool m_isChildItemQuery;

	private Dictionary<string, ClientQueryProperty> m_properties = new Dictionary<string, ClientQueryProperty>();

	private bool m_selectAllProperties;

	private List<ClientQueryInternal> m_subQueries = new List<ClientQueryInternal>();

	private ChunkStringBuilder m_childItemFilterSb;

	private SerializationContext m_childItemFilterSerializationContext;

	internal ClientRuntimeContext Context => m_context;

	internal ClientQueryInternal RootQuery => m_rootQuery;

	public bool IsChildItemQuery => m_isChildItemQuery;

	internal bool HasChildItemQuery => m_childItemQuery != null;

	public ClientQueryInternal ChildItemQuery
	{
		get
		{
			if (m_childItemQuery == null)
			{
				m_childItemQuery = new ClientQueryInternal(null, "_Child_Items_", subQuery: true, this);
				m_childItemQuery.SetIsChildItemQuery();
			}
			return m_childItemQuery;
		}
	}

	internal bool ChildItemFilterSet => m_childItemFilterSb != null;

	internal SerializationContext ChildItemExpressionSerializationContext
	{
		get
		{
			if (m_childItemFilterSerializationContext == null)
			{
				m_childItemFilterSerializationContext = new SerializationContext(Context);
			}
			return m_childItemFilterSerializationContext;
		}
	}

	public ClientQueryInternal(ClientObject obj, string name, bool subQuery, ClientQueryInternal parentQuery)
		: base(subQuery ? null : obj.Path, name)
	{
		if (!subQuery && (obj.Path == null || !obj.Path.IsValid))
		{
			throw new ClientRequestException(Resources.GetString("NoObjectPathAssociatedWithObject"));
		}
		if (subQuery)
		{
			if (parentQuery == null)
			{
				throw new ArgumentNullException("parentQuery");
			}
			m_rootQuery = parentQuery.RootQuery;
			m_context = parentQuery.Context;
		}
		else
		{
			if (obj == null)
			{
				throw new ArgumentNullException("obj");
			}
			m_rootQuery = this;
			m_context = obj.Context;
		}
	}

	internal void SetIsChildItemQuery()
	{
		m_isChildItemQuery = true;
	}

	public ClientQueryInternal Select(string propertyName)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentException("propertyName", Resources.GetString("RequestEmptyQueryName"));
		}
		ClientQueryProperty value = null;
		if (!m_properties.TryGetValue(propertyName, out value))
		{
			value = new ClientQueryProperty();
			m_properties[propertyName] = value;
		}
		if (value.Query != null)
		{
			throw new ArgumentOutOfRangeException("propertyName");
		}
		value.ScalarProperty = true;
		value.ScalarPropertySet = true;
		return this;
	}

	public ClientQueryInternal SelectWithAll(string propertyName)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentException("propertyName", Resources.GetString("RequestEmptyQueryName"));
		}
		ClientQueryProperty value = null;
		if (!m_properties.TryGetValue(propertyName, out value))
		{
			value = new ClientQueryProperty();
			m_properties[propertyName] = value;
		}
		value.SelectAll = true;
		value.SelectAllSet = true;
		return this;
	}

	public ClientQueryInternal SelectAllProperties()
	{
		m_selectAllProperties = true;
		return this;
	}

	public ClientQueryInternal SelectSubQuery(ClientQueryInternal subQuery)
	{
		if (string.IsNullOrEmpty(subQuery.Name))
		{
			throw new ArgumentException("subQuery", Resources.GetString("RequestEmptyQueryName"));
		}
		ClientQueryProperty value = null;
		if (m_properties.TryGetValue(subQuery.Name, out value))
		{
			if (value.ScalarPropertySet && value.ScalarProperty)
			{
				throw ClientUtility.CreateArgumentException("subQuery");
			}
			if (value.Query != null && value.Query != subQuery)
			{
				throw ClientUtility.CreateArgumentException("subQuery");
			}
			value.Query = subQuery;
		}
		else
		{
			value = new ClientQueryProperty();
			value.Query = subQuery;
			m_properties[subQuery.Name] = value;
		}
		return this;
	}

	internal ClientQueryInternal GetSubQuery(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		ClientQueryProperty value = null;
		if (m_properties.TryGetValue(name, out value))
		{
			return value.Query;
		}
		return null;
	}

	internal ClientQueryInternal ChildItemFilterExpression(ChunkStringBuilder childItemFilterExpression)
	{
		if (!m_isChildItemQuery)
		{
			throw new InvalidOperationException();
		}
		if (childItemFilterExpression == null)
		{
			throw new ArgumentOutOfRangeException("childItemFilterExpression");
		}
		if (m_childItemFilterSb != null)
		{
			throw new InvalidQueryExpressionException();
		}
		m_childItemFilterSb = childItemFilterExpression;
		return this;
	}

	internal void WriteInnerXmlTo(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement("Query");
		WriteInnerXmlCoreTo(writer, serializationContext);
		writer.WriteEndElement();
		if (m_childItemQuery != null)
		{
			writer.WriteStartElement("ChildItemQuery");
			m_childItemQuery.WriteInnerXmlCoreTo(writer, serializationContext);
			writer.WriteEndElement();
		}
	}

	internal void WriteInnerXmlCoreTo(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteAttributeString("SelectAllProperties", m_selectAllProperties ? "true" : "false");
		writer.WriteStartElement("Properties");
		foreach (string key in m_properties.Keys)
		{
			ClientQueryProperty clientQueryProperty = m_properties[key];
			writer.WriteStartElement("Property");
			writer.WriteAttributeString("Name", key);
			if (clientQueryProperty.ScalarPropertySet)
			{
				writer.WriteAttributeString("ScalarProperty", clientQueryProperty.ScalarProperty ? "true" : "false");
			}
			if (clientQueryProperty.SelectAllSet)
			{
				writer.WriteAttributeString("SelectAll", clientQueryProperty.SelectAll ? "true" : "false");
			}
			if (clientQueryProperty.Query != null)
			{
				clientQueryProperty.Query.WriteInnerXmlTo(writer, serializationContext);
			}
			writer.WriteEndElement();
		}
		writer.WriteEndElement();
		if (m_isChildItemQuery && m_childItemFilterSb != null)
		{
			writer.WriteStartElement("QueryableExpression");
			m_childItemFilterSb.WriteContentAsRawXml(writer);
			writer.WriteEndElement();
			if (m_childItemFilterSerializationContext != null)
			{
				serializationContext.MergeFrom(m_childItemFilterSerializationContext);
			}
		}
	}

	internal static void WriteFilterExpressionToXml(XmlWriter writer, SerializationContext serializationContext, LambdaExpression childItemFilterExpression)
	{
		writer.WriteStartElement("Test");
		writer.WriteStartElement("Parameters");
		writer.WriteStartElement("Parameter");
		writer.WriteAttributeString("Name", childItemFilterExpression.Parameters[0].Name);
		writer.WriteEndElement();
		writer.WriteEndElement();
		writer.WriteStartElement("Body");
		Dictionary<string, Type> dictionary = new Dictionary<string, Type>();
		dictionary.Add(childItemFilterExpression.Parameters[0].Name, childItemFilterExpression.Parameters[0].Type);
		Expression body = childItemFilterExpression.Body;
		ConditionalExpressionToXmlConverter conditionalExpressionToXmlConverter = new ConditionalExpressionToXmlConverter(body, writer, dictionary, serializationContext);
		conditionalExpressionToXmlConverter.Convert();
		writer.WriteEndElement();
		writer.WriteEndElement();
	}

	public override int GetHashCode()
	{
		return base.Id.GetHashCode();
	}

	public override bool Equals(object obj)
	{
		ClientQueryInternal query = obj as ClientQueryInternal;
		return Equals(query);
	}

	public bool Equals(ClientQueryInternal query)
	{
		if (query == null)
		{
			return false;
		}
		return base.Id == query.Id;
	}

	internal override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		writer.WriteStartElement("Query");
		writer.WriteAttributeString("Id", base.Id.ToString());
		writer.WriteAttributeString("ObjectPathId", base.Path.Id.ToString());
		serializationContext.AddObjectPath(base.Path);
		WriteInnerXmlTo(writer, serializationContext);
		writer.WriteEndElement();
	}
}
