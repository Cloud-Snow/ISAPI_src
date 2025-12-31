using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Threading;
using System.Xml;
using System.Xml.Schema;
using System.Xml.Serialization;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an object whose type can be modified at runtime.</summary>
[XmlRoot(Namespace = "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/DynamicType")]
public sealed class DynamicType : MarshalByRefObject, IDictionary<string, object>, ICollection<KeyValuePair<string, object>>, IEnumerable<KeyValuePair<string, object>>, IDictionary, ICollection, IEnumerable, IXmlSerializable
{
	internal class DynamicTypeEnumerator : IEnumerator<KeyValuePair<string, object>>, IDisposable, IEnumerator
	{
		private IDictionaryEnumerator enumerator;

		private KeyValuePair<string, object> current;

		private bool isCurrentSet;

		public KeyValuePair<string, object> Current
		{
			get
			{
				if (enumerator == null)
				{
					throw new ObjectDisposedException("this");
				}
				if (!isCurrentSet)
				{
					string key = enumerator.Key as string;
					object value = enumerator.Value;
					current = new KeyValuePair<string, object>(key, value);
					isCurrentSet = true;
				}
				return current;
			}
		}

		object IEnumerator.Current
		{
			get
			{
				if (enumerator == null)
				{
					throw new ObjectDisposedException("this");
				}
				return Current;
			}
		}

		internal DynamicTypeEnumerator(IDictionaryEnumerator enumerator)
		{
			this.enumerator = enumerator;
			isCurrentSet = false;
		}

		public void Dispose()
		{
			enumerator = null;
		}

		public bool MoveNext()
		{
			if (enumerator == null)
			{
				throw new ObjectDisposedException("this");
			}
			isCurrentSet = false;
			return enumerator.MoveNext();
		}

		public void Reset()
		{
			if (enumerator == null)
			{
				throw new ObjectDisposedException("this");
			}
			enumerator.Reset();
		}
	}

	private string name;

	private HybridDictionary store;

	private static Dictionary<Type, XmlSerializer> serializers;

	private static ReaderWriterLock serializerCacheLock = new ReaderWriterLock();

	/// <summary>Returns the name of the dynamic type.</summary>
	/// <returns>The name of the dynamic type.</returns>
	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			name = value;
		}
	}

	/// <summary>Returns the collection of keys in the collection.</summary>
	/// <returns>The key collection.</returns>
	public ICollection<string> Keys
	{
		get
		{
			Collection<string> collection = new Collection<string>();
			foreach (object key in store.Keys)
			{
				collection.Add((string)key);
			}
			return collection;
		}
	}

	/// <summary>Returns the collection of values in the dynamic type.</summary>
	/// <returns>The value collection in the dynamic type.</returns>
	public ICollection<object> Values
	{
		get
		{
			Collection<object> collection = new Collection<object>();
			foreach (object value in store.Values)
			{
				collection.Add(value);
			}
			return collection;
		}
	}

	/// <summary>Returns an item at a specific key.</summary>
	/// <returns>The item searched for.</returns>
	/// <param name="key">The key of the item.</param>
	public object this[string key]
	{
		get
		{
			return store[key];
		}
		set
		{
			store[key] = value;
		}
	}

	/// <summary>Returns the number of fields in the dynamic type.</summary>
	/// <returns>The number of fields.</returns>
	public int Count => store.Count;

	/// <summary>Checks to see if the dynamic type is read-only.</summary>
	/// <returns>true if read-only; otherwise, false.</returns>
	public bool IsReadOnly => store.IsReadOnly;

	/// <summary>Checks to see if the items in the collection are of fixed size. </summary>
	/// <returns>true if fixed size; otherwise, false.</returns>
	bool IDictionary.IsFixedSize => store.IsFixedSize;

	/// <summary>Checks to see if the items in the collection are read-only.</summary>
	/// <returns>true if read-only; otherwise, false.</returns>
	bool IDictionary.IsReadOnly => store.IsReadOnly;

	/// <summary>Returns the collection of keys in the collection.</summary>
	/// <returns>The key collection.</returns>
	ICollection IDictionary.Keys => store.Keys;

	/// <summary>Returns the collection of values in the collection.</summary>
	/// <returns>The value collection.</returns>
	ICollection IDictionary.Values => store.Values;

	/// <summary>Searches the collection for a specific item using its key.</summary>
	/// <returns>The collection item.</returns>
	/// <param name="key">The key of the item to search for.</param>
	object IDictionary.this[object key]
	{
		get
		{
			return store[key];
		}
		set
		{
			if (key == null)
			{
				throw new ArgumentNullException("key");
			}
			store[(string)key] = value;
		}
	}

	/// <summary>Checks to see if the dynamic type is synchronized.</summary>
	/// <returns>true if synchronized; otherwise, false.</returns>
	bool ICollection.IsSynchronized => store.IsSynchronized;

	/// <summary>Synchronizes the root of the collection.</summary>
	/// <returns>The root of the collection.</returns>
	object ICollection.SyncRoot => store.SyncRoot;

	/// <summary>Constructs a new instance of the class.</summary>
	public DynamicType()
		: this(string.Empty)
	{
	}

	/// <summary>Constructs a new instance of the class by using the name of this object's type.</summary>
	/// <param name="name">The name of this object's type.</param>
	public DynamicType(string name)
	{
		this.name = name;
		store = new HybridDictionary();
	}

	/// <summary>Constructs a new instance of the class by using the number of children.</summary>
	/// <param name="numberOfChildren">The initial number of slots for fields of this type.</param>
	public DynamicType(int numberOfChildren)
		: this(string.Empty, numberOfChildren)
	{
	}

	/// <summary>Constructs a new instance of the class by using the name of this object's type and the number of children.</summary>
	/// <param name="name">The name of this object's type.</param>
	/// <param name="numberOfChildren">The initial number of slots for fields of this type.</param>
	public DynamicType(string name, int numberOfChildren)
	{
		this.name = name;
		store = new HybridDictionary(numberOfChildren);
	}

	/// <summary>Adds a key/value pair to the collection.</summary>
	/// <param name="key">The key object.</param>
	/// <param name="value">The value object.</param>
	public void Add(string key, object value)
	{
		store.Add(key, value);
	}

	/// <summary>Checks to see if the collection contains a specific key.</summary>
	/// <returns>true if the key is found; otherwise, false.</returns>
	/// <param name="key">The key to search for.</param>
	public bool ContainsKey(string key)
	{
		return store.Contains(key);
	}

	/// <summary>Removes an item with a specified key string from the collection.</summary>
	/// <returns>true if succeeded; otherwise, false.</returns>
	/// <param name="key">The key of the item to be removed.</param>
	public bool Remove(string key)
	{
		bool flag = store.Contains(key);
		if (flag)
		{
			store.Remove(key);
		}
		return flag;
	}

	/// <summary>Searches for a value in the collection.</summary>
	/// <returns>true if found; otherwise, false.</returns>
	/// <param name="key">The key of the item.</param>
	/// <param name="value">The value of the item.</param>
	public bool TryGetValue(string key, out object value)
	{
		value = null;
		bool flag = store.Contains(key);
		if (flag)
		{
			value = store[key];
		}
		return flag;
	}

	/// <summary>Adds an object to the collection.</summary>
	/// <param name="item">The object to be added to the collection.</param>
	public void Add(KeyValuePair<string, object> item)
	{
		store.Add(item.Key, item.Value);
	}

	/// <summary>Removes all the items. </summary>
	public void Clear()
	{
		store.Clear();
	}

	/// <summary>Checks to see if the collection contains a specific item.</summary>
	/// <returns>true if the item is found; otherwise, false.</returns>
	/// <param name="item">The item object to search for.</param>
	public bool Contains(KeyValuePair<string, object> item)
	{
		object value = null;
		bool flag = TryGetValue(item.Key, out value);
		if (flag)
		{
			flag = value?.Equals(item.Value) ?? (item.Value == null);
		}
		return flag;
	}

	/// <summary>Copy the collection items to an object array starting at a specific index.</summary>
	/// <param name="array">The array to receive the items.</param>
	/// <param name="arrayIndex">The starting index.</param>
	public void CopyTo(KeyValuePair<string, object>[] array, int arrayIndex)
	{
		if (array == null)
		{
			throw new ArgumentNullException("array");
		}
		if (arrayIndex < 0)
		{
			throw new ArgumentOutOfRangeException("arrayIndex");
		}
		int num = arrayIndex;
		using IEnumerator<KeyValuePair<string, object>> enumerator = GetEnumerator();
		while (enumerator.MoveNext())
		{
			KeyValuePair<string, object> current = enumerator.Current;
			array[num++] = current;
		}
	}

	/// <summary>Removes an key/value entry from the collection. </summary>
	/// <returns>true if succeeded; otherwise, false.</returns>
	/// <param name="item">The entry to be removed.</param>
	public bool Remove(KeyValuePair<string, object> item)
	{
		bool flag = Contains(item);
		if (flag)
		{
			store.Remove(item.Key);
		}
		return flag;
	}

	/// <summary>Returns an enumerator to the collection.</summary>
	/// <returns>The returned enumerator.</returns>
	public IEnumerator<KeyValuePair<string, object>> GetEnumerator()
	{
		return new DynamicTypeEnumerator(store.GetEnumerator());
	}

	/// <summary>Returns an enumerator to the collection.</summary>
	/// <returns>The returned enumerator.</returns>
	IEnumerator IEnumerable.GetEnumerator()
	{
		return store.GetEnumerator();
	}

	/// <summary>Adds a key/value pair to the collection.</summary>
	/// <param name="key">The key object.</param>
	/// <param name="value">The value object.</param>
	void IDictionary.Add(object key, object value)
	{
		if (key == null)
		{
			throw new ArgumentNullException("key");
		}
		store.Add((string)key, value);
	}

	/// <summary>Checks to see if the collection contains a specific key object.</summary>
	/// <returns>true if found; otherwise, false.</returns>
	/// <param name="key">The key to search for.</param>
	bool IDictionary.Contains(object key)
	{
		return store.Contains(key);
	}

	/// <summary>Returns an enumerator to the dictionary.</summary>
	/// <returns>The returned enumerator.</returns>
	IDictionaryEnumerator IDictionary.GetEnumerator()
	{
		return store.GetEnumerator();
	}

	/// <summary>Removes a specified object from the collection.</summary>
	/// <param name="key">The key object of the item to be removed.</param>
	void IDictionary.Remove(object key)
	{
		store.Remove(key);
	}

	/// <summary>Copies the collection items to an array starting at a specific index.</summary>
	/// <param name="array">The destination array.</param>
	/// <param name="index">The starting index.</param>
	void ICollection.CopyTo(Array array, int index)
	{
		store.CopyTo(array, index);
	}

	private static XmlSerializer GetSerializer(Type t)
	{
		XmlSerializer value = null;
		try
		{
			serializerCacheLock.AcquireReaderLock(-1);
			if (serializers == null)
			{
				serializerCacheLock.UpgradeToWriterLock(-1);
				serializers = new Dictionary<Type, XmlSerializer>();
				value = new XmlSerializer(t);
				serializers.Add(t, value);
			}
			else if (!serializers.TryGetValue(t, out value))
			{
				serializerCacheLock.UpgradeToWriterLock(-1);
				value = new XmlSerializer(t);
				serializers.Add(t, value);
			}
		}
		finally
		{
			serializerCacheLock.ReleaseLock();
		}
		return value;
	}

	/// <summary>Returns the XML schema.</summary>
	/// <returns>The XML schema.</returns>
	public XmlSchema GetSchema()
	{
		return null;
	}

	/// <summary>Reads an XML document.</summary>
	/// <param name="reader">The XML reader.</param>
	public void ReadXml(XmlReader reader)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		reader.ReadStartElement();
		while (reader.Name == "DynamicField" && reader.NamespaceURI == "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/DynamicType")
		{
			bool isEmptyElement = reader.IsEmptyElement;
			string attribute = reader.GetAttribute("Name");
			string attribute2 = reader.GetAttribute("Type");
			reader.ReadStartElement("DynamicField", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/DynamicType");
			if (string.IsNullOrEmpty(attribute2))
			{
				Add(attribute, null);
			}
			else
			{
				Type type = Type.GetType(attribute2);
				object obj;
				if (typeof(ICollection<object>).IsAssignableFrom(type))
				{
					obj = ((!type.IsArray) ? Activator.CreateInstance(type) : new List<object>());
					DeserializeCollection(reader, (ICollection<object>)obj);
					if (type.IsArray)
					{
						obj = ((List<object>)obj).ToArray();
					}
				}
				else
				{
					XmlSerializer serializer = GetSerializer(type);
					obj = serializer.Deserialize(reader);
				}
				Add(attribute, obj);
			}
			if (!isEmptyElement)
			{
				reader.ReadEndElement();
			}
		}
		reader.ReadEndElement();
	}

	/// <summary>Writes an XML document.</summary>
	/// <param name="writer">The XML writer.</param>
	public void WriteXml(XmlWriter writer)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		using IEnumerator<KeyValuePair<string, object>> enumerator = GetEnumerator();
		while (enumerator.MoveNext())
		{
			KeyValuePair<string, object> current = enumerator.Current;
			writer.WriteStartElement("DynamicField", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/DynamicType");
			writer.WriteAttributeString("Name", current.Key);
			Type type = ((current.Value == null) ? null : current.Value.GetType());
			writer.WriteAttributeString("Type", (type == null) ? string.Empty : type.AssemblyQualifiedName);
			if (type != null)
			{
				if (typeof(ICollection<object>).IsAssignableFrom(type))
				{
					SerializeCollection(writer, (ICollection<object>)current.Value);
				}
				else
				{
					XmlSerializer serializer = GetSerializer(type);
					serializer.Serialize(writer, current.Value);
				}
			}
			writer.WriteEndElement();
		}
	}

	private void SerializeCollection(XmlWriter writer, ICollection<object> collection)
	{
		foreach (object item in collection)
		{
			writer.WriteStartElement("CollectionItem", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/DynamicType");
			Type type = item?.GetType();
			writer.WriteAttributeString("Type", (type == null) ? string.Empty : type.AssemblyQualifiedName);
			if (type != null)
			{
				if (typeof(ICollection<object>).IsAssignableFrom(type))
				{
					SerializeCollection(writer, (ICollection<object>)item);
				}
				else
				{
					XmlSerializer serializer = GetSerializer(type);
					serializer.Serialize(writer, item);
				}
			}
			writer.WriteEndElement();
		}
	}

	private void DeserializeCollection(XmlReader reader, ICollection<object> collection)
	{
		while (reader.Name == "CollectionItem" && reader.NamespaceURI == "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/DynamicType")
		{
			bool isEmptyElement = reader.IsEmptyElement;
			string attribute = reader.GetAttribute("Type");
			reader.ReadStartElement("CollectionItem", "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog/DynamicType");
			if (string.IsNullOrEmpty(attribute))
			{
				collection.Add(null);
			}
			else
			{
				Type type = Type.GetType(attribute);
				object obj;
				if (typeof(ICollection<object>).IsAssignableFrom(type))
				{
					obj = Activator.CreateInstance(type);
					DeserializeCollection(reader, (ICollection<object>)obj);
				}
				else
				{
					XmlSerializer serializer = GetSerializer(type);
					obj = serializer.Deserialize(reader);
				}
				collection.Add(obj);
			}
			if (!isEmptyElement)
			{
				reader.ReadEndElement();
			}
		}
	}
}
