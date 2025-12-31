using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary> A structure which represents properties of the records repository. The structure consists of four strings which include the name of the object, the value, the type of the object, and any other information.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType(Namespace = "http://schemas.microsoft.com/sharepoint/soap/recordsrepository/")]
public sealed class RecordsRepositoryProperty
{
	/// <summary>A string which indicates the name of the site object.</summary>
	public string Name;

	public string DisplayName;

	/// <summary>A string which provides the list value in relation to the site object.</summary>
	public string Value;

	/// <summary>A string which provides the object type which relates to the site object.</summary>
	public string Type;

	/// <summary>A string which provides additional information relating to the site object.</summary>
	public string Other;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.RecordsRepositoryProperty" /> class.</summary>
	public RecordsRepositoryProperty()
	{
	}
}
