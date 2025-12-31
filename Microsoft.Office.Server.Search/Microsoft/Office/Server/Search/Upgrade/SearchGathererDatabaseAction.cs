using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class SearchGathererDatabaseAction : SPDatabaseAction
{
	private const string strErrCantAccessDB = "FAILURE: can't move data into database '{1}'. can't access SearchGathererDatabaseSequence.";

	private const string strErrCantMoveData = "{2}: moving {0} data into database '{1}' failed.";

	private ISqlSession sqlSession;

	protected Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseSequence DatabaseSequence => base.SPSequence as Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseSequence;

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
