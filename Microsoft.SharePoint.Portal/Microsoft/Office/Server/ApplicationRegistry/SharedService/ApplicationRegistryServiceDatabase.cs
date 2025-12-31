using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using System.Security.Principal;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.ApplicationRegistry.SharedService;

[Guid("65A4E4FB-9204-4a6d-B896-5D532EEE47F0")]
internal sealed class ApplicationRegistryServiceDatabase : SPDatabase
{
	private SqlSession sqlSession;

	private object syncRoot = new object();

	[Persisted]
	private string accountToGrantAccess;

	internal SqlSession SqlSession
	{
		get
		{
			if (sqlSession == null)
			{
				lock (syncRoot)
				{
					if (sqlSession == null)
					{
						sqlSession = new SqlSession(base.DatabaseConnectionString);
					}
				}
			}
			return sqlSession;
		}
	}

	public ApplicationRegistryServiceDatabase()
	{
	}

	public ApplicationRegistryServiceDatabase(string name, SPDatabaseServiceInstance serviceInstance)
		: base(name, serviceInstance)
	{
	}

	public override void Provision()
	{
		base.Status = SPObjectStatus.Provisioning;
		Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(1);
		dictionary.Add(DatabaseOptions.AutoClose, value: false);
		SPDatabase.Provision(base.DatabaseConnectionString, SPUtility.GetCurrentGenericSetupPath("Template\\sql\\sps\\application_registry.sql"), dictionary);
		base.Status = SPObjectStatus.Online;
		if (accountToGrantAccess != null)
		{
			GrantAccess(new SecurityIdentifier(accountToGrantAccess), "db_owner");
			accountToGrantAccess = null;
		}
		Update();
		SqlSession.ExecuteNonQuery(new SqlCommand("UPDATE [AR_MetadataObjectSecurity] SET [IdentityName] = SUSER_NAME(), [RawSid] = SUSER_SID()"));
	}

	internal new void GrantAccess(SecurityIdentifier sid, string role)
	{
		base.GrantAccess(sid, role);
	}

	internal void SetGrantAccess(SecurityIdentifier sid)
	{
		if (accountToGrantAccess == null)
		{
			accountToGrantAccess = sid.Value;
			Update();
			return;
		}
		throw new InvalidOperationException();
	}

	public override void Delete()
	{
		if (SqlSession != null)
		{
			SqlSession.ClearPool();
		}
		base.Delete();
	}
}
