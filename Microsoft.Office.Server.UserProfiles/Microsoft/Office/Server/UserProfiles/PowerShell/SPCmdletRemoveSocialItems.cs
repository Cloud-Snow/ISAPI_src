using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Remove", "SPSocialItemByDate", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletRemoveSocialItems : SPCmdlet
{
	private SPServiceApplicationProxyPipeBind m_profileServiceApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private SPSiteSubscriptionPipeBind m_SiteSubscription;

	private Guid m_PartitionID;

	private bool m_removeTags;

	private bool m_removeComments;

	private bool m_removeRatings;

	private DateTime m_endDate;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind ProfileServiceApplicationProxy
	{
		get
		{
			return m_profileServiceApplicationProxy;
		}
		set
		{
			m_profileServiceApplicationProxy = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPSiteSubscriptionPipeBind SiteSubscription
	{
		get
		{
			return m_SiteSubscription;
		}
		set
		{
			m_SiteSubscription = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool RemoveTags
	{
		get
		{
			return m_removeTags;
		}
		set
		{
			m_removeTags = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool RemoveComments
	{
		get
		{
			return m_removeComments;
		}
		set
		{
			m_removeComments = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool RemoveRatings
	{
		get
		{
			return m_removeRatings;
		}
		set
		{
			m_removeRatings = value;
		}
	}

	[Parameter(Mandatory = true)]
	[ValidateNotNull]
	public DateTime EndDate
	{
		get
		{
			return m_endDate;
		}
		set
		{
			m_endDate = value;
		}
	}

	protected override void InternalValidate()
	{
		Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.TagsAndNotesDeprecationStub("Remove-SPSocialItemByDate");
		m_userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (m_profileServiceApplicationProxy == null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Exception ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteSubscription(m_userProfileApplicationProxy, SiteSubscription, out m_PartitionID);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!m_userProfileApplicationProxy.CheckAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_WrongPermissions")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		if (!ShouldProcess("SiteSubscription_" + m_PartitionID.ToString()))
		{
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_Admin_RemoveSocialItems");
		SqlParameter sqlParameter = new SqlParameter("@NumTagsRemoved", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter2 = new SqlParameter("@NumCommentsRemoved", SqlDbType.Int);
		sqlParameter2.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter3 = new SqlParameter("@NumRatingsRemoved", SqlDbType.Int);
		sqlParameter3.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter4 = new SqlParameter("@NumUrlsRemoved", SqlDbType.Int);
		sqlParameter4.Direction = ParameterDirection.Output;
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@RemoveComments", SqlDbType.Bit).Value = m_removeComments;
		sqlCommand.Parameters.Add("@RemoveRatings", SqlDbType.Bit).Value = m_removeRatings;
		sqlCommand.Parameters.Add("@RemoveTags", SqlDbType.Bit).Value = m_removeTags;
		sqlCommand.Parameters.Add("@EndDate", SqlDbType.DateTime).Value = m_endDate;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlCommand.Parameters.Add(sqlParameter2);
		sqlCommand.Parameters.Add(sqlParameter3);
		sqlCommand.Parameters.Add(sqlParameter4);
		int connectionTimeout = m_userProfileApplicationProxy.SocialDBSqlSession.ConnectionTimeout;
		try
		{
			m_userProfileApplicationProxy.SocialDBSqlSession.ConnectionTimeout = 1048575;
			m_userProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		}
		finally
		{
			m_userProfileApplicationProxy.SocialDBSqlSession.ConnectionTimeout = connectionTimeout;
		}
		WriteResult(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UserProfilePowerShell_OutputSPRemoveSocialItems"), sqlParameter.Value, sqlParameter2.Value, sqlParameter3.Value, sqlParameter4.Value));
	}
}
