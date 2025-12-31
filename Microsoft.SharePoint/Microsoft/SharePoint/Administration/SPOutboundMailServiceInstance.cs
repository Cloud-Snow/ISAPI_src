using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Respresents an instance of a Simple Mail Transfer Protocol (SMTP) service that is used in Windows SharePoint Services to send outbound mail.</summary>
[Guid("FF859B31-F963-4683-A9E8-7CAE97A867B8")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPOutboundMailServiceInstance : SPServiceInstance
{
	public override SPActionLink ManageLink => new SPActionLink("/_admin/globalemailconfig.aspx");

	public SPOutboundMailServiceInstance()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPOutboundMailServiceInstance" /> class based on the specified name and server.</summary>
	/// <param name="name">A string that contains the name of the new service.</param>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server on which which to create the service instance.</param>
	public SPOutboundMailServiceInstance(string name, SPServer server)
		: base(name, server, (server == null) ? null : ((server.ConfigurationDatabase == null) ? null : ((server.ConfigurationDatabase.Farm == null) ? null : ((server.ConfigurationDatabase.Farm.Services == null) ? null : server.ConfigurationDatabase.Farm.Services.GetValue<SPOutboundMailService>()))))
	{
		base.Status = SPObjectStatus.Online;
	}

	/// <summary>Removes all references to the outgoing mail service instance.</summary>
	public void RemoveAllReferences()
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		SPOutboundMailServiceInstance outboundMailServiceInstance = local.OutboundMailServiceInstance;
		if (outboundMailServiceInstance != null && base.Id == outboundMailServiceInstance.Id)
		{
			local.OutboundMailServiceInstance = null;
			local.Update();
		}
		foreach (SPWebApplication webApplication in SPWebService.ContentService.WebApplications)
		{
			SPWebApplication sPWebApplication = webApplication;
			if (sPWebApplication != null)
			{
				SPOutboundMailServiceInstance outboundMailServiceInstance2 = sPWebApplication.OutboundMailServiceInstance;
				if (outboundMailServiceInstance2 != null && base.Id == outboundMailServiceInstance2.Id)
				{
					sPWebApplication.OutboundMailServiceInstance = null;
					sPWebApplication.Update();
				}
			}
		}
	}
}
