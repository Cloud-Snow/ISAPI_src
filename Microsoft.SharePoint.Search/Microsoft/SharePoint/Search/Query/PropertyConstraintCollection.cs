using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Search.Query.PropertyConstraint" /> objects.</summary>
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PropertyConstraintCollection
{
	[DataMember]
	private List<PropertyConstraint> m_constraints;

	/// <summary>Gets the number of <see cref="T:Microsoft.SharePoint.Search.Query.PropertyConstraint" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer representing the number of property constraints in the collection.</returns>
	public int Count => m_constraints.Count;

	/// <summary>Gets the property constraint at the specified index in the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Search.Query.PropertyConstraint" /> object.</returns>
	/// <param name="index">A 32-bit integer that specifies the position in the index.</param>
	public PropertyConstraint this[int index] => m_constraints[index];

	internal PropertyConstraintCollection()
	{
		m_constraints = new List<PropertyConstraint>();
	}

	internal void AddConstraint(string prop, string[] values)
	{
		m_constraints.Add(new PropertyConstraint(prop, values));
	}

	/// <summary>Returns an enumerator that can be used to access the items in the crawl rule collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		return m_constraints.GetEnumerator();
	}
}
