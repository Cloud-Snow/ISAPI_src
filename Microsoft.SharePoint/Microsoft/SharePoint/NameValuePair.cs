using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Defines a name/value pair that can be set or retrieved.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
[XmlType(TypeName = "Property")]
public sealed class NameValuePair
{
	private string m_name;

	private object m_value;

	/// <summary>Gets or sets the name in the name value pair.</summary>
	/// <returns>A string that contains the name.</returns>
	public string Name
	{
		get
		{
			return m_name;
		}
		set
		{
			m_name = value;
		}
	}

	/// <summary>Gets or sets the value in the name value pair.</summary>
	/// <returns>An object that represents the value.</returns>
	public object Value
	{
		get
		{
			return m_value;
		}
		set
		{
			m_value = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.NameValuePair" /> class.</summary>
	public NameValuePair()
	{
	}
}
