using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[Cmdlet("Install", "FASTSearchAdminDatabase")]
internal sealed class InstallAdminDatabaseCommand : PSCmdlet
{
	private const string DATABASE = "FASTSearchAdminDatabase";

	public const string INSTALL_DATABASE_COMMAND = "Install-FASTSearchAdminDatabase";

	[Parameter(Mandatory = false)]
	public string DbConnection { get; set; }

	[Parameter(Mandatory = false)]
	public string DbServer { get; set; }

	[Parameter(Mandatory = false)]
	public string DbName { get; set; }

	[Parameter(Mandatory = false)]
	public bool Upgrade { get; set; }

	[Parameter]
	public SwitchParameter Force { get; set; }

	protected override void ProcessRecord()
	{
		try
		{
			string text = null;
			if (DbServer != null)
			{
				string text2 = ((DbName == null) ? "FASTSearchAdminDatabase" : DbName);
				text = "Data Source=" + DbServer + ";Database=" + text2 + ";Integrated Security=True;";
			}
			if (DbConnection != null)
			{
				text = DbConnection;
			}
			Provisioning p = ((text != null) ? new Provisioning(text) : new Provisioning());
			InstallDbSchema(p);
		}
		catch (Exception ex)
		{
			WriteVerbose(ex.ToString());
			ThrowTerminatingError(new ErrorRecord(ex, ErrorCodeRes.UnKnownError, ErrorCategory.OperationStopped, null));
		}
	}

	private void InstallDbSchema(Provisioning p)
	{
		if ((bool)Force)
		{
			p.ReInstallDatabaseSchema();
		}
		else if (p.DatabaseSchemaIsInstalled)
		{
			if (Upgrade)
			{
				p.UpgradeDatabaseSchema();
			}
			else
			{
				WriteVerbose("Database schema already installed.");
			}
		}
		else
		{
			p.InstallDatabaseSchema();
		}
	}
}
