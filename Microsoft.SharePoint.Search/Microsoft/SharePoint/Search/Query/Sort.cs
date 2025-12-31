using System;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Defines how the search results are sorted.</summary>
[ClientCallableType(Name = "Sort", ServerTypeId = "{2CD54EF7-C2B3-4405-BCE3-EC521D35A7EB}", ValueObject = true)]
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
public sealed class Sort
{
	[DataMember]
	internal string strProperty;

	[DataMember]
	internal SortDirection direction;

	/// <summary>Gets the name for a property by which the search results are ordered.</summary>
	/// <returns>A string containing the property name.</returns>
	[ClientCallableProperty]
	public string Property
	{
		get
		{
			return strProperty;
		}
		set
		{
			strProperty = value;
		}
	}

	/// <summary>Gets the direction in which the search results are ordered.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.SharePoint.Search.Query.SortDirection" /> enumeration specifying the sort direction for search results.</returns>
	[ClientCallableProperty]
	public SortDirection Direction
	{
		get
		{
			return direction;
		}
		set
		{
			direction = value;
		}
	}

	/// <param name="other"></param>
	public override bool Equals(object other)
	{
		if (!(other is Sort sort))
		{
			return false;
		}
		if (direction == sort.direction && string.Compare(strProperty, sort.strProperty, ignoreCase: true, CultureInfo.InvariantCulture) == 0)
		{
			return true;
		}
		return false;
	}

	public override int GetHashCode()
	{
		int num = (int)direction;
		if (strProperty == null)
		{
			return num;
		}
		return SearchAdminUtils.CombineHashCodes(strProperty.GetHashCode(), num);
	}

	public Sort()
	{
	}
}
