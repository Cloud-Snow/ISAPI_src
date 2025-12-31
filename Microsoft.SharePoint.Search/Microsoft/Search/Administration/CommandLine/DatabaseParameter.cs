using System.Data.SqlClient;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class DatabaseParameter : Parameter
{
	private string defaultDatabaseServer;

	private string defaultDatabaseName;

	private ActionParameter dependentParameter;

	internal override bool IsMissing
	{
		get
		{
			if (dependentParameter != null && (dependentParameter.Action == Action.AttachContentDatabase || dependentParameter.Action == Action.DetachContentDatabase))
			{
				m_Fields[1].Required = true;
			}
			return base.IsMissing;
		}
	}

	internal string DefaultDatabaseName => defaultDatabaseName;

	internal string DefaultDatabaseServer => defaultDatabaseServer;

	internal string ConnectionString => SearchAdminUtils.MakeConnectionString(GetValue(0), GetValue(1), GetValue(2), GetValue(3));

	internal string DatabaseServer => GetValue(0);

	internal string DatabaseName => GetValue(1);

	internal string SqlAuthLogin => GetValue(2);

	internal string SqlAuthPassword => GetValue(3);

	internal DatabaseParameter(SqlConnectionStringBuilder defaultBuilder, ActionParameter dependentParameter)
		: base("database", new Field[0], new NonEmptyValidator(4))
	{
		this.dependentParameter = dependentParameter;
		defaultDatabaseServer = defaultBuilder.DataSource;
		int num = SPServer.Local.Address.IndexOf('.');
		defaultDatabaseName = "WSS_Search_" + ((num > 0) ? SPServer.Local.Address.Substring(0, num) : SPServer.Local.Address);
		if (SPServer.Local != null)
		{
			SPSearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
			if (value != null)
			{
				SPSearchDatabase searchDatabase = value.SearchDatabase;
				if (searchDatabase != null)
				{
					defaultDatabaseServer = searchDatabase.ServiceInstance.NormalizedDataSource;
					defaultDatabaseName = searchDatabase.Name;
				}
			}
		}
		m_Fields = new Field[4]
		{
			new Field(null, required: false),
			new Field(null, required: false),
			new Field(null, required: false),
			new Field(null, required: false)
		};
	}

	internal override void Initialize()
	{
		if (dependentParameter.Action != Action.Stop)
		{
			if (m_Fields[2].Value != null && m_Fields[2].Value.Length == 0)
			{
				m_Fields[2].Value = null;
				m_Fields[2].IsSpecified = true;
			}
			else if (m_Fields[2].Value != null && m_Fields[2].Value.Length > 0)
			{
				m_Fields[2].IsSpecified = true;
			}
		}
		if (dependentParameter.Action == Action.None)
		{
			string databaseServer = DatabaseServer;
			string databaseName = DatabaseName;
			_ = SqlAuthLogin;
			string sqlAuthPassword = SqlAuthPassword;
			if ((databaseServer != null && databaseServer.Trim().Length > 0) || (databaseName != null && databaseName.Trim().Length > 0) || m_Fields[2].IsSpecified || (sqlAuthPassword != null && sqlAuthPassword.Trim().Length > 0))
			{
				if (databaseServer == null || databaseServer.Trim().Length == 0)
				{
					m_Fields[0].Value = defaultDatabaseServer;
				}
				if (databaseName == null || databaseName.Trim().Length == 0)
				{
					m_Fields[1].Value = DefaultDatabaseName;
				}
			}
		}
		else
		{
			if (dependentParameter.Action == Action.Stop)
			{
				return;
			}
			string databaseServer2 = DatabaseServer;
			if (databaseServer2 == null || databaseServer2.Trim().Length == 0)
			{
				m_Fields[0].Value = defaultDatabaseServer;
			}
			if (dependentParameter.Action == Action.Start)
			{
				string databaseName2 = DatabaseName;
				if (databaseName2 == null || databaseName2.Trim().Length == 0)
				{
					m_Fields[1].Value = DefaultDatabaseName;
				}
			}
		}
	}
}
