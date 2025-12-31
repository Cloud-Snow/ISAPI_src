using System;
using System.Globalization;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Export", "SPUserProfilePartitionData", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletExportProfileTenant : SPCmdlet
{
	private int m_batchSize = 1000;

	private SPDatabase m_sourceDatabase;

	private SPServer m_server;

	private Guid[] m_SiteSubscriptionIDs;

	private string m_fileName;

	private string m_databaseOwner;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public Guid[] SubscriptionIDs
	{
		get
		{
			return m_SiteSubscriptionIDs;
		}
		set
		{
			m_SiteSubscriptionIDs = value;
		}
	}

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string FileName
	{
		get
		{
			return m_fileName;
		}
		set
		{
			m_fileName = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPDatabasePipeBind SourceDatabase { get; set; }

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	public SPServerPipeBind Server { get; set; }

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	[ValidateRange(0, 100000)]
	public int BatchSize
	{
		get
		{
			return m_batchSize;
		}
		set
		{
			m_batchSize = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public string DatabaseOwner
	{
		get
		{
			return m_databaseOwner;
		}
		set
		{
			m_databaseOwner = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public SwitchParameter ExcludeEventLogs { get; set; }

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public SwitchParameter SetStateToHidden { get; set; }

	protected override void InternalValidate()
	{
		m_sourceDatabase = SourceDatabase.Read();
		m_server = ((Server != null) ? Server.Read() : null);
		if (null == m_sourceDatabase || (!(m_sourceDatabase is Microsoft.Office.Server.Administration.ProfileDatabase) && !(m_sourceDatabase is SPContentDatabase)))
		{
			WriteError(new InvalidOperationException("The Database parameter must be set properly."), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (m_SiteSubscriptionIDs == null || m_SiteSubscriptionIDs.Length == 0)
		{
			WriteError(new InvalidOperationException("The SubscriptionIDs parameter is null or empty."), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		if (!ShouldProcess(m_sourceDatabase.ToString()))
		{
			return;
		}
		DateTime utcNow = DateTime.UtcNow;
		WriteVerbose("Creating transfer database");
		Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase profileTransferDatabase = Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase.CreateDatabase(m_fileName, m_SiteSubscriptionIDs, m_sourceDatabase, m_batchSize, m_server, m_databaseOwner);
		bool flag = false;
		try
		{
			WriteVerbose("Exporting data");
			profileTransferDatabase.ExportData(this, ExcludeEventLogs.IsPresent, SetStateToHidden.IsPresent);
		}
		catch (Exception)
		{
			flag = true;
			throw;
		}
		finally
		{
			if (flag)
			{
				WriteVerbose("Deleting transfer database");
				profileTransferDatabase.DeleteDB();
			}
			else
			{
				WriteVerbose("Detaching transfer database");
				profileTransferDatabase.DetachDB();
			}
		}
		WriteVerbose(string.Format(CultureInfo.InvariantCulture, "Execution time: {0}", new object[1] { DateTime.UtcNow.Subtract(utcNow).ToString() }));
	}
}
