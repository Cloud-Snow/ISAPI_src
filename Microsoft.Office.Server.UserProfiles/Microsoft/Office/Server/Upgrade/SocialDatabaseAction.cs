using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class SocialDatabaseAction : SPDatabaseAction
{
	private ISqlSession m_sqlSession;

	protected override ISqlSession SqlSession
	{
		get
		{
			if (m_sqlSession == null)
			{
				m_sqlSession = TransactionalSqlSession.GetSession(SocialDatabase.DatabaseConnectionString, allowCommit: true);
			}
			return m_sqlSession;
		}
	}

	protected Microsoft.Office.Server.Administration.SocialDatabase SocialDatabase => base.UpgradableObject as Microsoft.Office.Server.Administration.SocialDatabase;
}
