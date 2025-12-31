using System.Security.Permissions;
using System.Web;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Represents the set of controls that compose the Inbox in the Outlook Web Access Web Part.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:owainboxwebpart")]
public class OWAInboxPart : OWAPartBase
{
	/// <summary>Gets or sets the display name of the mailbox user.</summary>
	public override string ViewName
	{
		get
		{
			if (string.IsNullOrEmpty(m_strViewName))
			{
				return "Two Line";
			}
			return m_strViewName;
		}
		set
		{
			base.ViewName = value;
		}
	}

	/// <summary>Retrieves the name of the folder from the Microsoft Exchange Server 2007 data store.</summary>
	public override string ExchangeFolderName => "inbox";

	/// <summary>Constructs an Outlook Web Access Inbox Web Part part.</summary>
	public OWAInboxPart()
	{
	}
}
