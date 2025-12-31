using System;
using System.Configuration;
using System.Data.SqlClient;
using System.IO;
using System.Text.RegularExpressions;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal sealed class Provisioning
{
	private const string MasterDB = "master";

	private const string Schema = "admin";

	private const string SchemaResource = "Microsoft.SharePoint.Search.Extended.Administration.Common.etc.create-schema.sql";

	private const int SchemaVersion = 1;

	private const string VersionRegex = "Version=([\\.0-9]+)";

	private const string DatabaseRegex = "Database=([^;]*)";

	private const string DBResource = "Microsoft.SharePoint.Search.Extended.Administration.AdminConnectionString";

	private readonly string Database;

	private readonly string DbConnection;

	public string[] SdkVersion
	{
		get
		{
			Match match = Regex.Match(GetType().Assembly.FullName, "Version=([\\.0-9]+)");
			return match.Groups[1].Value.Split('.');
		}
	}

	public string DatabaseConnectionString => DbConnection;

	public string MasterConnectionString => DatabaseConnectionString.Replace("Database=" + Database, "Database=master");

	public static string DatabaseSchemaName => "admin";

	public bool DatabaseSchemaIsInstalled => 1.Equals(ExecScalar(MasterConnectionString, "select count(*) from sys.databases where name = @a", Database));

	public int InstalledDatabaseSchemaVersion => (int)ExecScalar(DatabaseConnectionString, "select top 1 version from admin.meta");

	public static int SupportedDatabaseSchemaVersion => 1;

	public Provisioning()
		: this((ConfigurationManager.ConnectionStrings["Microsoft.SharePoint.Search.Extended.Administration.AdminConnectionString"] == null) ? null : ConfigurationManager.ConnectionStrings["Microsoft.SharePoint.Search.Extended.Administration.AdminConnectionString"].ConnectionString)
	{
	}

	public Provisioning(string DbConnection)
	{
		this.DbConnection = DbConnection;
		if (DbConnection == null)
		{
			throw new ArgumentException("No database connection string Microsoft.SharePoint.Search.Extended.Administration.AdminConnectionString is defined in application config");
		}
		Database = ParseDatabase(DbConnection);
	}

	private static string ParseDatabase(string constr)
	{
		Regex regex = new Regex("Database=([^;]*)");
		return regex.Matches(constr)[0].Groups[1].Value;
	}

	public void CreateDatabase(string name)
	{
		using SqlConnection sqlConnection = new SqlConnection(MasterConnectionString);
		sqlConnection.Open();
		new SqlCommand("use master", sqlConnection).ExecuteScalar();
		SqlCommand sqlCommand = new SqlCommand("if not exists (select * from sys.databases where name = @db) create database \"" + name + "\"", sqlConnection);
		sqlCommand.Parameters.AddWithValue("@db", name);
		sqlCommand.ExecuteNonQuery();
	}

	public void DropDatabase(string name)
	{
		using SqlConnection sqlConnection = new SqlConnection(MasterConnectionString);
		sqlConnection.Open();
		new SqlCommand("use master", sqlConnection).ExecuteScalar();
		SqlCommand sqlCommand = new SqlCommand("if exists (select * from sys.databases where name = @db) drop database \"" + name + "\"", sqlConnection);
		sqlCommand.Parameters.AddWithValue("@db", name);
		sqlCommand.ExecuteNonQuery();
	}

	public void InstallDatabaseSchema()
	{
		lock (this)
		{
			if (!DatabaseSchemaIsInstalled)
			{
				ReInstallDatabaseSchema();
			}
		}
	}

	public void UninstallDatabase()
	{
		lock (this)
		{
			DropDatabase(Database);
		}
	}

	public void ReInstallDatabaseSchema()
	{
		lock (this)
		{
			CreateDatabase(Database);
			Stream manifestResourceStream = GetType().Assembly.GetManifestResourceStream("Microsoft.SharePoint.Search.Extended.Administration.Common.etc.create-schema.sql");
			StringWriter stringWriter = new StringWriter();
			using (StreamReader streamReader = new StreamReader(manifestResourceStream))
			{
				string value;
				while ((value = streamReader.ReadLine()) != null)
				{
					stringWriter.WriteLine(value);
				}
			}
			string text = stringWriter.ToString();
			string[] array = text.Split(new string[1] { "\ngo" }, StringSplitOptions.RemoveEmptyEntries);
			using SqlConnection sqlConnection = new SqlConnection(DatabaseConnectionString);
			sqlConnection.Open();
			string[] array2 = array;
			foreach (string cmdText in array2)
			{
				SqlCommand sqlCommand = new SqlCommand(cmdText, sqlConnection);
				sqlCommand.ExecuteNonQuery();
			}
			sqlConnection.ChangeDatabase("master");
		}
	}

	public void UpgradeDatabaseSchema()
	{
		lock (this)
		{
			int installedDatabaseSchemaVersion = InstalledDatabaseSchemaVersion;
			int supportedDatabaseSchemaVersion = SupportedDatabaseSchemaVersion;
			if (installedDatabaseSchemaVersion > supportedDatabaseSchemaVersion)
			{
				throw new NotSupportedException("The installed database schema is newer than the supported version. (" + installedDatabaseSchemaVersion + " > " + supportedDatabaseSchemaVersion + ")");
			}
			if (installedDatabaseSchemaVersion < supportedDatabaseSchemaVersion)
			{
				throw new NotImplementedException();
			}
		}
	}

	private static object ExecScalar(string connectionString, string query)
	{
		return ExecScalar(connectionString, query, null);
	}

	private static object ExecScalar(string connectionString, string query, string a)
	{
		using SqlConnection sqlConnection = new SqlConnection(connectionString);
		sqlConnection.Open();
		SqlTransaction sqlTransaction = sqlConnection.BeginTransaction();
		try
		{
			SqlCommand sqlCommand = new SqlCommand(query, sqlConnection, sqlTransaction);
			if (a != null)
			{
				sqlCommand.Parameters.AddWithValue("@a", a);
			}
			object result = sqlCommand.ExecuteScalar();
			sqlTransaction.Commit();
			return result;
		}
		catch
		{
			sqlTransaction.Rollback();
			throw;
		}
		finally
		{
			sqlTransaction.Dispose();
			sqlConnection.ChangeDatabase("master");
		}
	}
}
