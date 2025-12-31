using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Remove", "SPActivityItems", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletRemoveActivityItems : SPCmdlet
{
	private bool m_AllItems;

	private int m_ID = -1;

	private string m_SearchText;

	private Guid m_PartitionID;

	private SPServiceApplicationProxyPipeBind m_profileServiceApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private SPSiteSubscriptionPipeBind m_SiteSubscription;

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
	public bool AllItems
	{
		get
		{
			return m_AllItems;
		}
		set
		{
			m_AllItems = value;
		}
	}

	[Parameter(Mandatory = false)]
	public int ID
	{
		get
		{
			return m_ID;
		}
		set
		{
			m_ID = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string SearchText
	{
		get
		{
			return m_SearchText;
		}
		set
		{
			m_SearchText = value;
		}
	}

	protected override void InternalValidate()
	{
		m_userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (null == m_userProfileApplicationProxy)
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

	internal static string SafeSqlLikeClauseLiteral(string inputSQL, bool encodeApostrophe)
	{
		string text = inputSQL;
		if (encodeApostrophe)
		{
			text = text.Replace("'", "''");
		}
		text = text.Replace("[", "[[]");
		text = text.Replace("%", "[%]");
		return text.Replace("_", "[_]");
	}

	protected override void InternalProcessRecord()
	{
		if (!m_AllItems && m_ID == -1 && m_SearchText == null)
		{
			WriteResult(0);
			return;
		}
		string format = "update {0}.ActivityEventsPublished set TemplateVariable=''";
		string format2 = "update {0}.ActivityEventsConsolidated set TemplateVariable=''";
		string text = "";
		if (m_ID != -1)
		{
			text = text + " where ActivityEventID=" + m_ID;
		}
		if (m_SearchText != null)
		{
			text = ((text.Length <= 0) ? (text + " where ") : (text + " and "));
			text = text + "TemplateVariable like '%" + SafeSqlLikeClauseLiteral(m_SearchText, encodeApostrophe: true) + "%'";
		}
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			int num = 0;
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(m_PartitionID, out dbSchema);
			sqlCommand.CommandText = string.Format(CultureInfo.InvariantCulture, format, new object[1] { dbSchema }) + text;
			int connectionTimeout = profileDatabaseSqlSession.ConnectionTimeout;
			try
			{
				profileDatabaseSqlSession.ConnectionTimeout = 1048575;
				num = profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			finally
			{
				profileDatabaseSqlSession.ConnectionTimeout = connectionTimeout;
			}
			WriteResult(num);
		}
		using SqlCommand sqlCommand2 = new SqlCommand();
		int num2 = 0;
		string dbSchema2;
		SqlSession profileDatabaseSqlSession2 = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(m_PartitionID, out dbSchema2);
		sqlCommand2.CommandText = string.Format(CultureInfo.InvariantCulture, format2, new object[1] { dbSchema2 }) + text;
		int connectionTimeout = profileDatabaseSqlSession2.ConnectionTimeout;
		try
		{
			profileDatabaseSqlSession2.ConnectionTimeout = 1048575;
			num2 = profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
		}
		finally
		{
			profileDatabaseSqlSession2.ConnectionTimeout = connectionTimeout;
		}
		WriteResult(num2);
	}
}
