using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Abstract class that represents the upgrade sequence for a site collection.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPSiteSequence : SPActionSequence, ISchemaVersioned
{
	private SPSite m_site;

	private SPContentDatabase m_contentDatabase;

	private Version m_verSchema;

	private Version m_verSchemaPrevious;

	/// <summary>Gets the site collection of the sequence.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site collection.</returns>
	public SPSite Site
	{
		get
		{
			if (m_site == null)
			{
				m_site = base.UpgradableObject as SPSite;
				if (m_site != null)
				{
					Invalidate();
				}
			}
			return m_site;
		}
	}

	public SPContentDatabase ContentDatabase
	{
		get
		{
			if (m_contentDatabase == null)
			{
				m_contentDatabase = Site.ContentDatabase;
			}
			return m_contentDatabase;
		}
	}

	public int TargetCompatibilityLevel
	{
		get
		{
			if (!base.Session.V2VSiteUpgrade)
			{
				return Site.CompatibilityLevel;
			}
			return 15;
		}
	}

	/// <summary>Gets the target schema version for the site collection upgrade sequence.</summary>
	/// <returns>A System.Version object that represents the schema version.</returns>
	public Version TargetSchemaVersion
	{
		get
		{
			if (Site != null && !base.Session.V2VSiteUpgrade && Site.CompatibilityLevel < 15)
			{
				return PreviousTargetSchemaVersion;
			}
			if (m_verSchema == null)
			{
				m_verSchema = (SPUtility.GetAttribute(GetType(), typeof(TargetSchemaVersionAttribute), bRequired: true) as TargetSchemaVersionAttribute).TargetSchemaVersion;
			}
			return m_verSchema;
		}
	}

	internal Version PreviousTargetSchemaVersion
	{
		get
		{
			if (m_verSchemaPrevious == null)
			{
				m_verSchemaPrevious = SPUtility.GetLatestTargetSchemaVersionBeforeMajorVersion(GetType(), 15);
			}
			return m_verSchemaPrevious;
		}
	}

	/// <summary>Gets or sets the schema version of the site collection sequence.</summary>
	/// <returns>A System.Version object that represents the schema version.</returns>
	public Version SchemaVersion
	{
		get
		{
			return GetVersion(base.Id, null);
		}
		set
		{
			SetVersion(base.Id, value);
		}
	}

	public override bool CanUpgrade
	{
		get
		{
			if (Site.ContentDatabase.NeedsUpgradeOutOfCompatibilityRange)
			{
				return false;
			}
			return base.CanUpgrade;
		}
	}

	public override bool ContinueOnFailure => true;

	internal SPUpgradeSiteSession SiteSession => base.Session as SPUpgradeSiteSession;

	public virtual int ApplicableRootWebTemplate => 0;

	public override bool IsApplicable
	{
		get
		{
			if (ApplicableRootWebTemplate == 0)
			{
				return true;
			}
			return IsRootWebTemplate(ApplicableRootWebTemplate);
		}
	}

	/// <summary>Gets the connection string for the content database of the site collection.</summary>
	/// <returns>A string that contains the content database connection string.</returns>
	public virtual string ContentDatabaseConnectionString
	{
		get
		{
			SPManager instance = SPManager.Instance;
			string text = instance.UpgradeContext["SPContentDatabase3ConnectionString"];
			if (text == null)
			{
				text = Site.ContentDatabase.DatabaseConnectionString;
			}
			return text;
		}
	}

	protected bool IsRootWebTemplate(int templateId)
	{
		SqlSession sqlSession = Site.ContentDatabase.SqlSession;
		string cmdText = "\r\n                SELECT\r\n                    Webs.WebTemplate\r\n                FROM\r\n                    Sites\r\n                INNER JOIN\r\n                    Webs\r\n                ON\r\n                    Sites.Id = Webs.SiteId\r\n                WHERE\r\n                    Sites.Id = @SiteId AND\r\n                    Webs.ParentWebId IS NULL\r\n                ";
		using (SqlCommand sqlCommand = new SqlCommand(cmdText))
		{
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier);
			sqlParameter.Value = Site.ID;
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read() && !sqlDataReader.IsDBNull(0))
			{
				int @int = sqlDataReader.GetInt32(0);
				return templateId == @int;
			}
		}
		return false;
	}

	internal void Invalidate()
	{
		m_verSchema = null;
		m_verSchemaPrevious = null;
	}

	/// <summary>Returns the associated site collection version based on the specified ID and default version.</summary>
	/// <returns>A System.Version object that represents the site collection version.</returns>
	/// <param name="id">A GUID that identifies the site collection.</param>
	/// <param name="defaultVersion">A System.Version object that represents the default version.</param>
	protected internal Version GetVersion(Guid id, Version defaultVersion)
	{
		Version value = defaultVersion;
		if (Site.UpgradeVersionsCache.Count == 0)
		{
			GetAllVersions();
		}
		if (Site.UpgradeVersionsCache.TryGetValue(id, out value))
		{
			return value;
		}
		SqlSession sqlSession = Site.ContentDatabase.SqlSession;
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_GetSiteVersion");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier);
		sqlParameter.Value = Site.ID;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier);
		sqlParameter2.Value = Guid.Empty;
		SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@VersionId", SqlDbType.UniqueIdentifier);
		sqlParameter3.Value = id;
		SqlParameter sqlParameter4 = sqlCommand.Parameters.Add("@Version", SqlDbType.NVarChar, 64);
		sqlParameter4.Direction = ParameterDirection.Output;
		sqlSession.ExecuteNonQuery(sqlCommand);
		if (sqlParameter4.Value != null && sqlParameter4.Value != DBNull.Value)
		{
			value = new Version((string)sqlParameter4.Value);
		}
		else
		{
			base.Log.DebugTag(2454475u, string.Format(CultureInfo.InvariantCulture, "Missing Version, Id = {0}.", new object[1] { id }));
			if (defaultVersion != null)
			{
				base.Log.DebugTag(2454476u, string.Format(CultureInfo.InvariantCulture, "Defaulting to Version = {0}, Id = {1}.", new object[2] { defaultVersion, id }));
				try
				{
					SetVersion(id, defaultVersion);
				}
				catch (Exception ex)
				{
					base.Log.InfoTag(2454477u, string.Format(CultureInfo.InvariantCulture, "Could not set version to {0} for version ID = {1}: {2}.", new object[3] { defaultVersion, id, ex }));
				}
			}
		}
		Site.UpgradeVersionsCache[id] = value;
		return value;
	}

	protected internal void GetAllVersions()
	{
		SqlSession sqlSession = Site.ContentDatabase.SqlSession;
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_GetAllSiteVersionsForWeb");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier);
		sqlParameter.Value = Site.ID;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier);
		sqlParameter2.Value = Guid.Empty;
		Version version = null;
		try
		{
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				if (!sqlDataReader.IsDBNull(0) && !sqlDataReader.IsDBNull(1))
				{
					Guid guid = sqlDataReader.GetGuid(0);
					version = new Version(sqlDataReader.GetString(1));
					Site.UpgradeVersionsCache[guid] = version;
				}
			}
		}
		catch (Exception ex)
		{
			base.Log.InfoTag(2454478u, string.Format(CultureInfo.InvariantCulture, "Could not get all versions for site {0} [{1}]: {2}.", new object[3] { Site, Site.ID, ex }));
		}
	}

	/// <summary>Sets the version of the site collection sequence within the Versions table of the Windows SharePoint Services database.</summary>
	/// <param name="id">A GUID that identifies the site collection.</param>
	/// <param name="version">A System.Version object that represents the version.</param>
	protected internal void SetVersion(Guid id, Version version)
	{
		if (null == version)
		{
			throw new ArgumentNullException();
		}
		Version version2 = GetVersion(id, null);
		if (version == version2)
		{
			if (base.Log.ShouldLog(LogLevel.Verbose))
			{
				base.Log.VerboseTag(2454479u, string.Format(CultureInfo.InvariantCulture, "Attempted to set SchemaVersion to {1} == {2} on Site Collection {0} -- skipping.", new object[3] { Site, version, version2 }));
			}
			return;
		}
		if (version != null && version < version2)
		{
			if (base.Log.ShouldLog(LogLevel.Warning))
			{
				base.Log.WarningTag(2454480u, string.Format(CultureInfo.InvariantCulture, "Attempted to set SchemaVersion to {1} < {2} on Site Collection {0}, Status = {1} -- skipping.", new object[3] { Site, version, version2 }));
			}
			return;
		}
		SqlSession sqlSession = Site.ContentDatabase.SqlSession;
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SetSiteVersion"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier);
			sqlParameter.Value = Site.ID;
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier);
			sqlParameter2.Value = Guid.Empty;
			SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@VersionId", SqlDbType.UniqueIdentifier);
			sqlParameter3.Value = id;
			SqlParameter sqlParameter4 = sqlCommand.Parameters.Add("@Version", SqlDbType.NVarChar, 64);
			sqlParameter4.Value = version.ToString();
			sqlSession.ExecuteNonQuery(sqlCommand);
		}
		if (Site != null)
		{
			Site.UpgradeVersionsCache[id] = version;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPSiteSequence" /> class.</summary>
	protected SPSiteSequence()
	{
	}
}
