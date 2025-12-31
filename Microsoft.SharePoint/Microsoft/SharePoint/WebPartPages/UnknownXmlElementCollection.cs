using System;
using System.Collections;
using System.Xml;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Contains the XML elements that were not mapped to a property on the Web Part during import. </summary>
public class UnknownXmlElementCollection : CollectionBase
{
	/// <summary>Gets an element in the collection based on the value of <paramref name="index" />.</summary>
	/// <returns>A System.Xml.XmlElement that represents an XML element.</returns>
	/// <param name="index">A 32-bit integer that contains the index of the item to retrieve from the collection.</param>
	public XmlElement this[int index] => (XmlElement)base.List[index];

	/// <summary>Gets the object that is used to synchronize access to the collection. </summary>
	/// <returns>Contains the object used to synchronize access to the collection.</returns>
	public object SyncRoot => this;

	/// <summary>Gets a value indicating whether access to the collection is synchronized. </summary>
	/// <returns>true if access to the collection is synchronized (thread safe); otherwise, false.</returns>
	public bool IsSynchronized => false;

	/// <summary>Used to add properties as serialized XML elements to the Web Part description file (.dwp) of a Web Part. </summary>
	/// <param name="e">Contains the unmapped XML element.</param>
	public void Add(XmlElement e)
	{
		base.List.Add(e);
	}

	/// <summary>Removes the first occurrence of a specific value in <paramref name="e" /> from the collection.</summary>
	/// <param name="e">Contains the name or index of the element to remove from the collection.</param>
	public void Remove(XmlElement e)
	{
		base.List.Remove(e);
	}

	/// <summary>Copies the items in the collection to an <paramref name="array" /> starting at the <paramref name="index" /> that is passed.</summary>
	/// <param name="array">The name of the array that you want to copy the collection to.</param>
	/// <param name="index">The point in the array at which you want to start copying the collection.</param>
	public void CopyTo(XmlElement[] array, int index)
	{
		if (array == null)
		{
			throw new ArgumentNullException();
		}
		for (int i = 0; i < base.Count; i++)
		{
			array.SetValue(this[i], index + i);
		}
	}

	/// <summary>Adds an item to the specified location in the collection. </summary>
	/// <param name="index">The index of the location in the collection.</param>
	/// <param name="value">The item to be inserted into the collection.</param>
	public void Insert(int index, XmlElement value)
	{
		base.List.Insert(index, value);
	}

	/// <summary>Provides support for iterating over the elements in UnknownXmlElementCollection.</summary>
	public new IEnumerator GetEnumerator()
	{
		return base.GetEnumerator();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.UnknownXmlElementCollection" /> class.</summary>
	public UnknownXmlElementCollection()
	{
	}
}
