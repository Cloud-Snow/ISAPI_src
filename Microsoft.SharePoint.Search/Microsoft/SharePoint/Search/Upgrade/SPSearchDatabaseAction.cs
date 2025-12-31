using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Search.Upgrade;

internal abstract class SPSearchDatabaseAction : SPDatabaseAction
{
	private ISqlSession sqlSession;

	protected override ISqlSession SqlSession
	{
		protected internal get
		{
			if (sqlSession == null && SearchDatabase != null)
			{
				sqlSession = TransactionalSqlSession.GetSession(SearchDatabase.DatabaseConnectionString, allowCommit: true);
			}
			return sqlSession;
		}
	}

	internal SPSearchDatabase SearchDatabase
	{
		get
		{
			if (base.SPSequence is SPSearchDatabaseSequence sPSearchDatabaseSequence)
			{
				return sPSearchDatabaseSequence.SearchDatabase;
			}
			return null;
		}
	}

	protected SPSearchServiceInstance SearchServiceInstance
	{
		get
		{
			if (base.SPSequence is SPSearchDatabaseSequence sPSearchDatabaseSequence)
			{
				return sPSearchDatabaseSequence.SearchServiceInstance;
			}
			return null;
		}
	}
}
