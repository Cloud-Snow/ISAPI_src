using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class StateDatabaseAction : SPDatabaseAction
{
	private ISqlSession sqlSession;

	protected StateDatabase UpgradingStateDatabase => ((StateDatabaseSequence)base.SPDatabaseSequence).UpgradingStateDatabase;

	protected override ISqlSession SqlSession
	{
		get
		{
			StateDatabase upgradingStateDatabase = UpgradingStateDatabase;
			if (sqlSession == null && upgradingStateDatabase != null)
			{
				sqlSession = TransactionalSqlSession.GetSession(upgradingStateDatabase.DatabaseConnectionString, allowCommit: true);
			}
			return sqlSession;
		}
	}
}
