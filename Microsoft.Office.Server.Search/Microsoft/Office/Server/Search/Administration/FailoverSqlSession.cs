using System;
using System.Data;
using System.Data.Common;
using System.Data.SqlClient;
using System.IO;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal class FailoverSqlSession : Microsoft.Office.Server.Search.Administration.IDbSession
{
	internal delegate Microsoft.Office.Server.Search.Administration.IDbSession SessionFactory(string connectionString);

	private Microsoft.Office.Server.Search.Administration.IDbSession session;

	private readonly SessionFactory sessionFactory;

	public string ConnectionString => session.ConnectionString;

	public FailoverSqlSession(string connectionString)
		: this(new Microsoft.Office.Server.Search.Administration.SqlSessionWrapper(connectionString), (string cs) => new Microsoft.Office.Server.Search.Administration.SqlSessionWrapper(cs))
	{
	}

	public FailoverSqlSession(SqlSession session)
		: this(new Microsoft.Office.Server.Search.Administration.SqlSessionWrapper(session), (string cs) => new Microsoft.Office.Server.Search.Administration.SqlSessionWrapper(cs))
	{
	}

	internal FailoverSqlSession(Microsoft.Office.Server.Search.Administration.IDbSession session, SessionFactory sessionFactory)
	{
		this.session = session;
		this.sessionFactory = sessionFactory;
	}

	public int ExecuteNonQuery(SqlCommand command)
	{
		return ExecuteWithFailover((Microsoft.Office.Server.Search.Administration.IDbSession s) => s.ExecuteNonQuery(command));
	}

	public IDataReader ExecuteReader(SqlCommand command)
	{
		return ExecuteWithFailover((Microsoft.Office.Server.Search.Administration.IDbSession s) => s.ExecuteReader(command));
	}

	public IDataReader ExecuteReader(SqlCommand command, CommandBehavior behavior)
	{
		return ExecuteWithFailover((Microsoft.Office.Server.Search.Administration.IDbSession s) => s.ExecuteReader(command, behavior));
	}

	public void ExecuteScript(string path)
	{
		ExecuteWithFailover(delegate(Microsoft.Office.Server.Search.Administration.IDbSession s)
		{
			s.ExecuteScript(path);
		});
	}

	public void ExecuteScript(string path, int commandTimeout)
	{
		ExecuteWithFailover(delegate(Microsoft.Office.Server.Search.Administration.IDbSession s)
		{
			s.ExecuteScript(path, commandTimeout);
		});
	}

	public void ExecuteScript(TextReader textReader, int commandTimeout)
	{
		ExecuteWithFailover(delegate(Microsoft.Office.Server.Search.Administration.IDbSession s)
		{
			s.ExecuteScript(textReader, commandTimeout);
		});
	}

	public Guid GetNewGuid()
	{
		return ExecuteWithFailover((Microsoft.Office.Server.Search.Administration.IDbSession s) => s.GetNewGuid());
	}

	public bool HasTable(string tableName)
	{
		return ExecuteWithFailover((Microsoft.Office.Server.Search.Administration.IDbSession s) => s.HasTable(tableName));
	}

	public bool HasStoredProcedure(string procedureName)
	{
		return ExecuteWithFailover((Microsoft.Office.Server.Search.Administration.IDbSession s) => s.HasStoredProcedure(procedureName));
	}

	private void ExecuteWithFailover(Action<Microsoft.Office.Server.Search.Administration.IDbSession> action)
	{
		ExecuteWithFailover(delegate(Microsoft.Office.Server.Search.Administration.IDbSession sqlSession)
		{
			action(sqlSession);
			return 0;
		});
	}

	private T ExecuteWithFailover<T>(Func<Microsoft.Office.Server.Search.Administration.IDbSession, T> func)
	{
		Exception ex2;
		try
		{
			return func(session);
		}
		catch (DbException ex)
		{
			ex2 = ex;
		}
		catch (InvalidOperationException ex3)
		{
			ex2 = ex3;
		}
		string connectionString = session.ConnectionString;
		string text = RewriteToFailoverPartner(connectionString);
		if (text != null)
		{
			ULS.SendTraceTag(6387027u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to connect to database, switching principal and failover partner and retrying. Error message: {0}. Updated connection string: {1}", ex2.Message, text);
			session = sessionFactory(text);
			return func(session);
		}
		ULS.SendTraceTag(6387028u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Failed to connect to database, but no failover partner specified. Error message: {0}. Connection string: {1}", ex2.Message, connectionString);
		throw ex2.PreserveStackTrace();
	}

	internal static string RewriteToFailoverPartner(string connectionString)
	{
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(connectionString);
		if (string.IsNullOrEmpty(sqlConnectionStringBuilder.FailoverPartner))
		{
			return null;
		}
		string dataSource = sqlConnectionStringBuilder.DataSource;
		sqlConnectionStringBuilder.DataSource = sqlConnectionStringBuilder.FailoverPartner;
		sqlConnectionStringBuilder.FailoverPartner = dataSource;
		return sqlConnectionStringBuilder.ConnectionString;
	}
}
