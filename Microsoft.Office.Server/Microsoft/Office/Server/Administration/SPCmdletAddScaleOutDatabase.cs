using System;
using System.Management.Automation;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Add", "SPServerScaleOutDatabase", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletAddScaleOutDatabase : SPCmdlet
{
	[Parameter(Mandatory = true)]
	public SPServiceApplicationPipeBind ServiceApplication { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string DatabaseName { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public string DatabaseServer { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNullOrEmpty]
	public string DatabaseFailoverServer { get; set; }

	[Parameter(Mandatory = false)]
	[ValidateNotNull]
	public PSCredential DatabaseCredentials { get; set; }

	[Parameter(Mandatory = false)]
	public SwitchParameter DeferUpgradeActions { get; set; }

	protected override void InternalValidate()
	{
		SPServiceApplication sPServiceApplication = ServiceApplication.Read();
		if (sPServiceApplication == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseServiceApplicationNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		else
		{
			SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = sPServiceApplication as SPScaleOutDatabaseServiceApplicationBase;
			if (sPScaleOutDatabaseServiceApplicationBase == null)
			{
				WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabaseServiceApplication")), ErrorCategory.InvalidArgument, ServiceApplication);
				SkipProcessCurrentRecord();
			}
		}
		if (string.IsNullOrEmpty(DatabaseServer))
		{
			DatabaseServer = SPWebService.ContentService.DefaultDatabaseInstance.NormalizedDataSource;
		}
	}

	protected override void InternalProcessRecord()
	{
		SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = ServiceApplication.Read() as SPScaleOutDatabaseServiceApplicationBase;
		SPDatabase sPDatabase = null;
		string username = null;
		string password = null;
		if (DatabaseCredentials != null)
		{
			username = (DatabaseCredentials.UserName.Contains("@") ? DatabaseCredentials.UserName : DatabaseCredentials.GetNetworkCredential().UserName);
			password = GetPlainPasswordString(DatabaseCredentials);
		}
		SPDatabaseParameters parameters = SPDatabaseParameters.CreateParameters(DatabaseName, DatabaseServer, username, password, DatabaseFailoverServer, SPDatabaseParameterOptions.None);
		sPDatabase = sPScaleOutDatabaseServiceApplicationBase.AddDatabase(parameters, DeferUpgradeActions.ToBool());
		WriteObject(sPDatabase);
	}

	internal static string GetPlainPasswordString(PSCredential credentials)
	{
		if (credentials.Password == null)
		{
			return null;
		}
		IntPtr intPtr = Marshal.SecureStringToBSTR(credentials.Password);
		string result = Marshal.PtrToStringBSTR(intPtr);
		Marshal.ZeroFreeBSTR(intPtr);
		return result;
	}
}
