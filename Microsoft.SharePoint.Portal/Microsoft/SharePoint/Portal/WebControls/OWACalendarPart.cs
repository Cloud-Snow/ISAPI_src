using System.Security.Permissions;
using System.Web;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Represents the calendar part of the Outlook Web Access Web Part.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:owacalendarwebpart")]
public class OWACalendarPart : OWAPartBase
{
	/// <summary>Gets the name of the Microsoft Exchange Server 2007 folder that stores the calendar data for the current Outlook Web Access user.</summary>
	/// <returns>Returns a string representing the name of the Exchange 2007 folder.</returns>
	public override string ExchangeFolderName => "calendar";

	/// <summary>Constructs the <see cref="T:Microsoft.SharePoint.Portal.WebControls.OWACalendarPart" /> object.</summary>
	public OWACalendarPart()
	{
		base.RenderDesignTimeAsNormal = true;
	}
}
