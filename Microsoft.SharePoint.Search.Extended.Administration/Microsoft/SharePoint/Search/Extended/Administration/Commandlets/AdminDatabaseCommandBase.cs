using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

internal abstract class AdminDatabaseCommandBase : PSCmdlet
{
	protected const string DATABASE = "FASTSearchAdminDatabase";

	[Parameter(Mandatory = false)]
	public string DbConnection { get; set; }

	[Parameter(Mandatory = false)]
	public string DbServer { get; set; }

	[Parameter(Mandatory = false)]
	public string DbName { get; set; }

	internal abstract void ProcessRecordInternal(Provisioning p);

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
			ProcessRecordInternal(p);
		}
		catch (Exception ex)
		{
			WriteVerbose(ex.ToString());
			ThrowTerminatingError(new ErrorRecord(ex, ErrorCodeRes.UnKnownError, ErrorCategory.OperationStopped, null));
		}
	}
}
