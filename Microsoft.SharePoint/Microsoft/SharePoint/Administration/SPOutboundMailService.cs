using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a Simple Mail Transfer Protocol (SMTP) service that is used in Windows SharePoint Services to send outbound mail.</summary>
[Guid("2F4307E2-69AC-4213-9C71-F12554DE7BC8")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPOutboundMailService : SPService
{
	/// <summary>Gets the display name that is used to describe the object type in the administrative user interface.</summary>
	/// <returns>A string that contains the display name of the object type.</returns>
	public override string TypeName => SPResource.GetString("OutgoingEmailServiceInstanceTypeName");

	public override string Description => SPResource.GetString("OutgoingEmailServiceDescription");

	public override bool SystemService => true;

	public SPOutboundMailService()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPOutboundMailService" /> class based on the specified name and server farm.</summary>
	/// <param name="name">A string that contains the name of the new service.</param>
	/// <param name="farm">An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the server farm in which to create the service.</param>
	public SPOutboundMailService(string name, SPFarm farm)
		: base(name, farm)
	{
	}
}
