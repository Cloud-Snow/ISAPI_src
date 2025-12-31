using System;
using System.Globalization;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Import", "SPUserProfilePartitionData", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletImportProfileTenant : SPCmdlet
{
	private int m_batchSize = 1000;

	private SPDatabase m_targetDatabase;

	private SPServer m_server;

	private Guid[] m_SiteSubscriptionIDs;

	private string m_fileName;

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
	public SPDatabasePipeBind TargetDatabase { get; set; }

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
	public SwitchParameter SkipVersionCheck { get; set; }

	[Parameter(Mandatory = false, ValueFromPipeline = false)]
	public SwitchParameter ExcludeEventLogs { get; set; }

	protected override void InternalValidate()
	{
		m_targetDatabase = TargetDatabase.Read();
		m_server = ((Server != null) ? Server.Read() : null);
		if (null == m_targetDatabase || (!(m_targetDatabase is Microsoft.Office.Server.Administration.ProfileDatabase) && !(m_targetDatabase is SPContentDatabase)))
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
		if (!ShouldProcess(m_targetDatabase.Name))
		{
			return;
		}
		DateTime utcNow = DateTime.UtcNow;
		WriteVerbose("Attaching transfer database");
		Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase profileTransferDatabase = Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase.AttachDatabase(m_fileName, m_SiteSubscriptionIDs, m_targetDatabase, m_batchSize, m_server);
		try
		{
			if (!SkipVersionCheck.IsPresent)
			{
				profileTransferDatabase.CheckVersionsMatch();
			}
			WriteVerbose("Importing data");
			profileTransferDatabase.ImportData(this, ExcludeEventLogs.IsPresent);
		}
		finally
		{
			WriteVerbose("Detaching transfer database");
			profileTransferDatabase.DetachDB();
		}
		WriteVerbose(string.Format(CultureInfo.InvariantCulture, "Execution time: {0}", new object[1] { DateTime.UtcNow.Subtract(utcNow).ToString() }));
	}
}
