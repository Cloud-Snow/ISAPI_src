using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Provides an interface to create hierarchical <see cref="T:System.Xml.XmlDocument" /> objects from data sources that derive from the <see cref="T:System.Web.UI.IHierarchicalDataSource" /> class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISPHierarchyData : IHierarchyData
{
	/// <summary>Writes additional attributes that modify a node that has been associated with an <see cref="T:System.Xml.XmlDocument" />. The <see cref="T:System.Xml.XmlDocument" /> is the parent of the node to be modified.</summary>
	/// <param name="parentDoc">Represents an XML <see cref="T:System.Xml.XmlDocument" />.</param>
	/// <param name="node">Represents an <see cref="T:System.Xml.XmlElement" />       to which attributes are added.</param>
	void AddAttributes(XmlDocument parentDoc, ref XmlElement node);
}
