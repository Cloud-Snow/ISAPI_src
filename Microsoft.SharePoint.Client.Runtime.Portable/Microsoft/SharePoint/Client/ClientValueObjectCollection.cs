using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public abstract class ClientValueObjectCollection<T> : ClientValueObject, IEnumerable<T>, IEnumerable
{
	private List<T> m_data;

	[EditorBrowsable(EditorBrowsableState.Never)]
	protected virtual string ChildItemsName => null;

	public int Count
	{
		get
		{
			if (m_data == null)
			{
				return 0;
			}
			return m_data.Count;
		}
	}

	public T this[int index]
	{
		get
		{
			if (m_data == null || index < 0 || index >= m_data.Count)
			{
				throw new ArgumentOutOfRangeException("index");
			}
			return m_data[index];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		if (peekedName == "_Child_Items_" || (ChildItemsName != null && peekedName == ChildItemsName))
		{
			reader.ReadName();
			m_data = reader.ReadList<T>();
			return true;
		}
		return base.InitOnePropertyFromJson(peekedName, reader);
	}

	public void Add(T item)
	{
		if (m_data == null)
		{
			m_data = new List<T>();
		}
		m_data.Add(item);
	}

	public IEnumerator<T> GetEnumerator()
	{
		if (m_data == null)
		{
			yield break;
		}
		foreach (T datum in m_data)
		{
			yield return datum;
		}
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		if (m_data != null)
		{
			writer.WriteStartElement("Property");
			writer.WriteAttributeString("Name", "_Child_Items_");
			writer.WriteAttributeString("Type", "Array");
			foreach (T datum in m_data)
			{
				writer.WriteStartElement("Object");
				DataConvert.WriteValueToXmlElement(writer, datum, serializationContext);
				writer.WriteEndElement();
			}
			writer.WriteEndElement();
		}
		base.WriteToXml(writer, serializationContext);
	}
}
