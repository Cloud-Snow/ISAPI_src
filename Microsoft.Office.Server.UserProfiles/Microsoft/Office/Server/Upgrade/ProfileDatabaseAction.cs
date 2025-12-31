using System;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class ProfileDatabaseAction : SPDatabaseAction
{
	private ISqlSession m_sqlSession;

	protected override ISqlSession SqlSession
	{
		get
		{
			if (m_sqlSession == null)
			{
				m_sqlSession = TransactionalSqlSession.GetSession(ProfileDatabase.DatabaseConnectionString, allowCommit: true);
			}
			return m_sqlSession;
		}
	}

	protected Microsoft.Office.Server.Administration.ProfileDatabase ProfileDatabase => base.UpgradableObject as Microsoft.Office.Server.Administration.ProfileDatabase;

	protected Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication
	{
		get
		{
			base.Log.DebugTag(2467682u, "Identifying the parent UserProfileApplication...");
			Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
			foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in value.Applications)
			{
				if (application.ProfileDatabase.Id == ProfileDatabase.Id)
				{
					return application;
				}
			}
			base.Log.DebugTag(2467683u, "No parent UserProfileApplication found!");
			throw new InvalidOperationException();
		}
	}
}
