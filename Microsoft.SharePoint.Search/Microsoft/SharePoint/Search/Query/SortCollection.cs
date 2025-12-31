using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Search.Query.Sort" /> structures.</summary>
[ClientCallableType(Name = "SortCollection", ServerTypeId = "{F5A89F94-DB5D-4abe-B9EC-DC6B306DF93E}", CollectionChildItemType = typeof(Sort))]
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SortCollection : IEnumerable, ICloneable
{
	[DataMember]
	private List<Sort> m_elements;

	private static readonly int maxSortElements = 10;

	/// <summary>Gets the number of <see cref="T:Microsoft.SharePoint.Search.Query.Sort" /> structures in the collection.</summary>
	/// <returns>A 32-bit integer representing the number of Sort structures.</returns>
	public int Count => m_elements.Count;

	/// <summary>Gets the specified Sort structure from the collection.</summary>
	/// <param name="index">A 32-bit integer that specifies the index position. </param>
	public Sort this[int index] => m_elements[index];

	public SortCollection()
	{
		m_elements = new List<Sort>();
	}

	internal bool Exists(string strProperty)
	{
		List<Sort>.Enumerator enumerator = m_elements.GetEnumerator();
		while (enumerator.MoveNext())
		{
			if (string.Compare(enumerator.Current.Property, strProperty) == 0)
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Returns an enumerator that can be used to access the items in the crawl rule collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		return m_elements.GetEnumerator();
	}

	/// <summary>Adds a new <see cref="T:Microsoft.SharePoint.Search.Query.Sort" /> structure to the collection.</summary>
	/// <param name="strProperty">A string that specifies the name of the property to sort the results by.</param>
	/// <param name="direction">A value from the <see cref="T:Microsoft.SharePoint.Search.Query.SortDirection" /> enumeration.</param>
	[ClientCallableMethod(RequiredRight = ResourceRight.None)]
	public void Add(string strProperty, SortDirection direction)
	{
		if (m_elements.Count >= maxSortElements)
		{
			throw new NotSupportedException();
		}
		if (Exists(strProperty))
		{
			throw new ArgumentException();
		}
		Sort sort = new Sort();
		sort.strProperty = strProperty;
		sort.direction = direction;
		m_elements.Add(sort);
	}

	/// <summary>Removes all <see cref="T:Microsoft.SharePoint.Search.Query.Sort" /> structures from the collection.</summary>
	[ClientCallableMethod(RequiredRight = ResourceRight.None)]
	public void Clear()
	{
		m_elements.Clear();
	}

	public object Clone()
	{
		SortCollection sortCollection = new SortCollection();
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				Sort sort = (Sort)enumerator.Current;
				sortCollection.Add(sort.Property, sort.Direction);
			}
			return sortCollection;
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
	}

	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				Sort sort = (Sort)enumerator.Current;
				stringBuilder.AppendFormat("{0}:{1} ", sort.Property, sort.Direction.ToString());
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
		return stringBuilder.ToString();
	}
}
