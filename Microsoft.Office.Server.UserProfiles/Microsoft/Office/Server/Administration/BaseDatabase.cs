using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal abstract class BaseDatabase : SPDatabase
{
	private SqlSession m_SqlSession;

	protected internal new bool WasCreated => base.WasCreated;

	internal SqlSession SqlSession
	{
		get
		{
			if (m_SqlSession == null)
			{
				m_SqlSession = new SqlSession(base.DatabaseConnectionString);
			}
			return m_SqlSession;
		}
	}

	internal bool IsAvailable
	{
		get
		{
			bool result = false;
			try
			{
				SqlSession.TestConnection();
				result = true;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(5821639u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Failed to test connection to database [{0}]. Error {1}: {2}", base.DatabaseConnectionString, ex.Number, ex);
			}
			catch (Exception ex2)
			{
				if (SPUtility.FIsFatalException(ex2))
				{
					throw;
				}
				ULS.SendTraceTag(5821640u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Failed to test connection to database [{0}]. Exception: {1}", base.DatabaseConnectionString, ex2);
			}
			return result;
		}
	}

	public override bool CanSelectForBackup => false;

	public override bool CanSelectForRestore => false;

	public BaseDatabase()
	{
	}

	internal BaseDatabase(SPDatabaseParameters parameters)
		: base(parameters)
	{
		((SPPersistedUpgradableObject)this).NeedsUpgrade = true;
		base.Status = SPObjectStatus.Provisioning;
	}

	internal void RevokeApplicationAccess(SecurityIdentifier sid)
	{
		RevokeApplicationAccess(sid, "db_owner");
	}

	internal void RevokeApplicationAccess(SecurityIdentifier sid, string role)
	{
		DropRoleMember(sid, role);
	}

	internal void EnsureApplicationAccess(SecurityIdentifier sid)
	{
		EnsureApplicationAccess(sid, "db_owner");
	}

	internal void EnsureApplicationAccess(SecurityIdentifier sid, string role)
	{
		GrantAccess(sid, role);
	}
}
