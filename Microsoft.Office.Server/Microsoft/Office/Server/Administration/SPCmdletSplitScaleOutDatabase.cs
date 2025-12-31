using System;
using System.Globalization;
using System.Management.Automation;
using System.Net;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Split", "SPServerScaleOutDatabase", SupportsShouldProcess = true)]
[SPCmdlet(RequireUserFarmAdmin = true)]
internal class SPCmdletSplitScaleOutDatabase : SPCmdlet
{
	private const int DefaultSplitPercentage = 50;

	private const string ParameterSetNewDatabase = "NewDatabase";

	private const string ParameterSetExistingDatabase = "ExistingDatabase";

	private bool shouldInitializeTargetRange;

	[Parameter(Mandatory = true, ParameterSetName = "NewDatabase")]
	[ValidateNotNullOrEmpty]
	public string NewDatabaseName { get; set; }

	[Parameter(Mandatory = false, ParameterSetName = "NewDatabase")]
	[ValidateNotNullOrEmpty]
	public string NewDatabaseServer { get; set; }

	[Parameter(Mandatory = false, ParameterSetName = "NewDatabase")]
	[ValidateNotNullOrEmpty]
	public string NewDatabaseFailoverServer { get; set; }

	[Parameter(Mandatory = false, ParameterSetName = "NewDatabase")]
	[ValidateNotNull]
	public PSCredential NewDatabaseCredentials { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "ExistingDatabase")]
	[ValidateNotNull]
	public SPDatabasePipeBind TargetDatabase { get; set; }

	[Parameter(Mandatory = true)]
	public SPDatabasePipeBind SourceDatabase { get; set; }

	[Parameter(Mandatory = true)]
	public SPServiceApplicationPipeBind SourceServiceApplication { get; set; }

	[Parameter(Mandatory = false)]
	public int SourcePercentage { get; set; }

	[Parameter(Mandatory = false)]
	public SwitchParameter MoveLowerHalf { get; set; }

	public SPCmdletSplitScaleOutDatabase()
	{
		SourcePercentage = 50;
	}

	protected override void InternalValidate()
	{
		if (base.ParameterSetName == "NewDatabase")
		{
			if (string.IsNullOrEmpty(NewDatabaseName))
			{
				NewDatabaseName = string.Format(CultureInfo.CurrentCulture, "NewScaleOutDatabase_{0}", new object[1] { Guid.NewGuid().ToString("N") });
			}
			if (string.IsNullOrEmpty(NewDatabaseServer))
			{
				NewDatabaseServer = SPWebService.ContentService.DefaultDatabaseInstance.NormalizedDataSource;
			}
			SPServiceApplication sPServiceApplication = SourceServiceApplication.Read();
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
					WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabaseServiceApplication")), ErrorCategory.InvalidArgument, SourceServiceApplication);
					SkipProcessCurrentRecord();
				}
			}
		}
		SPDatabase sPDatabase = SourceDatabase.Read();
		SPScaleOutDatabase sPScaleOutDatabase = null;
		if (sPDatabase == null)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseNotFound")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		else
		{
			sPScaleOutDatabase = sPDatabase as SPScaleOutDatabase;
			if (sPScaleOutDatabase == null)
			{
				WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabase")), ErrorCategory.InvalidArgument, SourceDatabase);
				SkipProcessCurrentRecord();
			}
		}
		if (SourcePercentage < 1 || SourcePercentage > 100)
		{
			WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabaseSplitPercentage")), ErrorCategory.InvalidArgument, SourcePercentage);
			SkipProcessCurrentRecord();
		}
		if (base.ParameterSetName == "ExistingDatabase")
		{
			SPDatabase sPDatabase2 = TargetDatabase.Read();
			if (sPDatabase2 == null)
			{
				WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseNotFound")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
				return;
			}
			SPScaleOutDatabase sPScaleOutDatabase2 = sPDatabase2 as SPScaleOutDatabase;
			if (sPScaleOutDatabase2 == null)
			{
				WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabase")), ErrorCategory.InvalidArgument, TargetDatabase);
				SkipProcessCurrentRecord();
				return;
			}
			SPScaleOutDataRange dataRange = sPScaleOutDatabase.GetDataRange();
			SPScaleOutDataRange dataRange2 = sPScaleOutDatabase2.GetDataRange();
			bool flag = false;
			if (dataRange2 != null)
			{
				if (SPScaleOutDatabaseMap.CompareCompositeKey(dataRange2.RangeStart, dataRange.RangeEnd) == 0)
				{
					flag = false;
				}
				else if (SPScaleOutDatabaseMap.CompareCompositeKey(dataRange2.RangeEnd, dataRange.RangeStart) == 0)
				{
					flag = true;
				}
				if (MoveLowerHalf.IsPresent)
				{
					if (flag != MoveLowerHalf.ToBool())
					{
						WriteError(new InvalidOperationException(PowershellStringResourceManagerWrapper.GetResourceString("InvalidScaleOutDatabaseDataPartSelection")), ErrorCategory.InvalidArgument, MoveLowerHalf);
						SkipProcessCurrentRecord();
					}
				}
				else
				{
					MoveLowerHalf = flag;
				}
			}
			else
			{
				shouldInitializeTargetRange = true;
				if (!MoveLowerHalf.IsPresent)
				{
					MoveLowerHalf = false;
				}
			}
		}
		else
		{
			shouldInitializeTargetRange = true;
		}
	}

	protected override void InternalProcessRecord()
	{
		SPScaleOutDatabase sPScaleOutDatabase = SourceDatabase.Read() as SPScaleOutDatabase;
		SPScaleOutDatabaseServiceApplicationBase sPScaleOutDatabaseServiceApplicationBase = SourceServiceApplication.Read() as SPScaleOutDatabaseServiceApplicationBase;
		SPScaleOutDatabase sPScaleOutDatabase2 = null;
		if (base.ParameterSetName == "NewDatabase")
		{
			NetworkCredential credential = null;
			if (NewDatabaseCredentials != null)
			{
				credential = (NetworkCredential)NewDatabaseCredentials;
			}
			if (sPScaleOutDatabaseServiceApplicationBase != null)
			{
				SPDatabaseParameters parameters = SPDatabaseParameters.CreateParameters(NewDatabaseName, NewDatabaseServer, credential, NewDatabaseFailoverServer, SPDatabaseParameterOptions.None);
				sPScaleOutDatabase2 = sPScaleOutDatabaseServiceApplicationBase.AddDatabase(parameters);
			}
		}
		else
		{
			sPScaleOutDatabase2 = TargetDatabase.Read() as SPScaleOutDatabase;
		}
		if (shouldInitializeTargetRange)
		{
			SPScaleOutDataRange dataRange = sPScaleOutDatabase.GetDataRange();
			byte[] array = (MoveLowerHalf ? dataRange.RangeStart : dataRange.RangeEnd);
			sPScaleOutDatabase2.CreateDataRange(array, array);
		}
		try
		{
			sPScaleOutDatabase.MoveData(sPScaleOutDatabase2, SourcePercentage, !MoveLowerHalf.ToBool());
		}
		catch (Exception ex)
		{
			if (ex is SPException ex2 && ex2.Data.Contains("IsDataMoveInitializationError") && (bool)ex2.Data["IsDataMoveInitializationError"])
			{
				throw;
			}
			throw new SPException(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseDataMoveFailed"), ex);
		}
		WriteObject(PowershellStringResourceManagerWrapper.GetResourceString("ScaleOutDatabaseMoveSuccessful"));
	}
}
