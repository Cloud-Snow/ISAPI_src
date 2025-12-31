using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.AdministrationOperation;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents an instance of the incoming e-mail service that is used in Windows SharePoint Services for incoming e-mail timer jobs.</summary>
[Guid("05666005-EDD9-43C4-BC80-A26D119B2419")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPIncomingEmailServiceInstance : SPServiceInstance
{
	[Persisted]
	private string m_ServerDropFolder;

	/// <summary>Gets the drop folder that Windows SharePoint Services checks for incoming e-mail messages that arrive from the Simple Mail Transfer Protocol (SMTP) service.</summary>
	/// <returns>A string that contains the file system path to the drop folder, for example: c:\inetpub\mailroot\drop.</returns>
	public string EffectiveDropFolder
	{
		get
		{
			if (EmailService.UseAutomaticSettings)
			{
				return ServerDropFolder;
			}
			return EmailService.DropFolder;
		}
	}

	/// <summary>Gets or sets the drop folder that Windows SharePoint Services checks for incoming e-mail messages that arrive from the Simple Mail Transfer Protocol (SMTP) service.</summary>
	/// <returns>A string that contains the file system path to the drop folder, for example: c:\inetpub\mailroot\drop.</returns>
	public string ServerDropFolder
	{
		get
		{
			return m_ServerDropFolder;
		}
		set
		{
			m_ServerDropFolder = value;
		}
	}

	private SPIncomingEmailService EmailService => base.Service as SPIncomingEmailService;

	/// <summary>Configures the incoming e-mail service to use the settings of the default Simple Mail Transfer Protocol (SMTP) server in Internet Information Services (IIS).</summary>
	public void GetSettingsFromIis()
	{
		base.Server.RequireLocal();
		if (base.Status != SPObjectStatus.Online)
		{
			return;
		}
		SPAdministrationOperation sPAdministrationOperation = null;
		SPIisSmtpServer sPIisSmtpServer = null;
		string dropFolder = null;
		string fqdn = null;
		try
		{
			if (SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
			{
				sPIisSmtpServer = SPIisSmtpServer.GetDefaultInstance();
			}
			else
			{
				sPAdministrationOperation = SPAdministrationOperationClient.AdministrationOperation;
			}
			if (sPAdministrationOperation != null)
			{
				sPAdministrationOperation.DoGetDropFolderAndFqdnFromIisSmtp(out dropFolder, out fqdn);
			}
			else if (sPIisSmtpServer != null)
			{
				dropFolder = sPIisSmtpServer.DropDirectory;
				fqdn = sPIisSmtpServer.FullyQualifiedDomainName;
			}
		}
		finally
		{
			sPIisSmtpServer?.Dispose();
		}
		if (dropFolder == null)
		{
			base.Status = SPObjectStatus.Disabled;
			return;
		}
		if (sPAdministrationOperation != null)
		{
			sPAdministrationOperation.DoResetAcl(dropFolder, 1, append: true, isDirectory: true);
		}
		else
		{
			SPProvisioningAssistant.ResetAcl(new DirectoryInfo(dropFolder), SPAclGroupAccessLevel.WSSWPG_ReadExecute, append: true);
		}
		m_ServerDropFolder = dropFolder;
		Update();
		bool flag = false;
		if (string.IsNullOrEmpty(EmailService.ServerAddress))
		{
			EmailService.ServerAddress = fqdn;
			flag = true;
		}
		if (!EmailService.UseDirectoryManagementService && string.IsNullOrEmpty(EmailService.ServerDisplayAddress))
		{
			EmailService.ServerDisplayAddress = fqdn;
			flag = true;
		}
		if (flag)
		{
			EmailService.Update();
		}
	}

	internal void PushSettingsToIis()
	{
		base.Server.RequireLocal();
		if (base.Status != SPObjectStatus.Online)
		{
			return;
		}
		SPAdministrationOperation sPAdministrationOperation = null;
		SPIisSmtpServer sPIisSmtpServer = null;
		try
		{
			if (SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
			{
				sPIisSmtpServer = SPIisSmtpServer.GetDefaultInstance();
			}
			else
			{
				sPAdministrationOperation = SPAdministrationOperationClient.AdministrationOperation;
			}
			bool flag = false;
			if (sPAdministrationOperation != null)
			{
				flag = sPAdministrationOperation.DoConfigureIisSmtpSecurity(EmailService.GetIPRestrictionList());
			}
			else if (sPIisSmtpServer != null)
			{
				flag = sPIisSmtpServer.ConfigureSecurity(EmailService.GetIPRestrictionList());
			}
			if (!flag)
			{
				base.Status = SPObjectStatus.Disabled;
			}
		}
		finally
		{
			sPIisSmtpServer?.Dispose();
		}
	}

	internal void LogTimerJobError(string logTemplate, string exceptionMessage)
	{
		string @string = SPResource.GetString(logTemplate, base.Server.Address, exceptionMessage);
		ULSEvent.eventULS6599.Send(@string);
	}

	public SPIncomingEmailServiceInstance()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPIncomingEmailServiceInstance" /> class based on the specified service instance name, server, and incoming e-mail service.</summary>
	/// <param name="name">A string that contains the name of the new service.</param>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server on which the service instance is created.</param>
	/// <param name="service">An <see cref="T:Microsoft.SharePoint.Administration.SPIncomingEmailService" /> object that represents the incoming e-mail service.</param>
	public SPIncomingEmailServiceInstance(string name, SPServer server, SPIncomingEmailService service)
		: base(name, server, server.ConfigurationDatabase.Farm.Services.GetValue<SPIncomingEmailService>())
	{
	}

	/// <summary>Handles the incoming email messages in the drop folder of the server that is used by the incoming e-mail service instance.</summary>
	public void ProcessEmail()
	{
		base.Server.RequireLocal();
		SPEmailEngine.HandleEmailDirectory(EffectiveDropFolder);
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole)
		{
			return SPServerRole.Application == serverRole;
		}
		return true;
	}
}
