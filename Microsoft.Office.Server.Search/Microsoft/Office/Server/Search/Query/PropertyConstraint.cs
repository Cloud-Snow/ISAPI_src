using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents a property constraint and a set of constraining values.</summary>
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PropertyConstraint
{
	private string m_property;

	private string[] m_values;

	/// <summary>Gets the name of the property.</summary>
	/// <returns>A string that contains the name of the property.</returns>
	[DataMember]
	public string Property
	{
		get
		{
			return m_property;
		}
		internal set
		{
			m_property = value;
		}
	}

	/// <summary>Gets the value constraints of the property.</summary>
	/// <returns>A string Array containing the property value constraints.</returns>
	[DataMember]
	public string[] Values
	{
		get
		{
			return m_values;
		}
		internal set
		{
			m_values = value;
		}
	}

	internal PropertyConstraint(string prop, string[] values)
	{
		m_property = prop;
		m_values = values;
	}
}
