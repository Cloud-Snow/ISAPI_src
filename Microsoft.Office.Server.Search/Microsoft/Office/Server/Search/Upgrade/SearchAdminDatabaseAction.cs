using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class SearchAdminDatabaseAction : SPDatabaseAction
{
	private const string strErrCantAccessDB = "FAILURE : can't moving data into Database '{1}'. Can't access SearchAdminDatabaseSequence.";

	private const string strErrCantMoveData = "{2} : moving {0} data into Database '{1}' is failed.";

	private ISqlSession sqlSession;

	protected Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseSequence DatabaseSequence => base.SPSequence as Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseSequence;

	protected override ISqlSession SqlSession
	{
		get
		{
			if (sqlSession == null)
			{
				sqlSession = TransactionalSqlSession.GetSession(DatabaseSequence.SearchDatabase.DatabaseConnectionString);
			}
			return sqlSession;
		}
	}
}
