using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.Utilities.Win32;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class PersonalSiteConfiguration
{
	private Microsoft.Office.Server.Administration.UserProfileApplication m_UserProfileApplication;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_PartitionID;

	private SiteNameFormat m_PersonalSiteFormat;

	private string m_PersonalSiteInclusion = "";

	private string m_strReaders = "";

	private bool m_bIsMLSEnabled;

	private Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights ManageRights
	{
		get
		{
			if (PartitionMode != SPPartitionOptions.UnPartitioned)
			{
				return Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageTenants;
			}
			return Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles;
		}
	}

	private SPPartitionOptions PartitionMode
	{
		get
		{
			if (m_UserProfileApplication != null)
			{
				return SPServiceApplicationUtilities.GetPartitionOptions(m_UserProfileApplication);
			}
			if (m_UserProfileApplicationProxy != null)
			{
				return SPServiceApplicationProxyUtilities.GetPartitionOptions(m_UserProfileApplicationProxy);
			}
			throw new InvalidOperationException();
		}
	}

	internal string PersonalSiteReaders
	{
		get
		{
			EnsurePersonalSiteSettings();
			return m_strReaders;
		}
	}

	internal SiteNameFormat PersonalSiteFormat
	{
		get
		{
			EnsurePersonalSiteSettings();
			return m_PersonalSiteFormat;
		}
	}

	public string PersonalSiteInclusion
	{
		get
		{
			EnsurePersonalSiteSettings();
			return m_PersonalSiteInclusion;
		}
	}

	internal bool IsPersonalSiteMultipleLanguage
	{
		get
		{
			EnsurePersonalSiteSettings();
			return m_bIsMLSEnabled;
		}
	}

	internal PersonalSiteConfiguration(Microsoft.Office.Server.Administration.UserProfileApplication application, Guid partitionID)
	{
		m_UserProfileApplication = application;
		m_PartitionID = partitionID;
	}

	private PersonalSiteConfiguration(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, Guid partitionID)
	{
		m_UserProfileApplicationProxy = proxy;
		m_PartitionID = partitionID;
	}

	private void DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights rights)
	{
		if (m_UserProfileApplication != null)
		{
			m_UserProfileApplication.DemandAdministrationAccess(rights);
			return;
		}
		if (m_UserProfileApplicationProxy != null)
		{
			m_UserProfileApplicationProxy.DemandAdministrationAccess(rights);
			return;
		}
		throw new UnauthorizedAccessException();
	}

	private void ClearPartitionPropertiesCache()
	{
		if (m_UserProfileApplication != null)
		{
			m_UserProfileApplication.ClearPartitionProperties(m_PartitionID);
			return;
		}
		if (m_UserProfileApplicationProxy != null)
		{
			m_UserProfileApplicationProxy.ClearPartitionCaches(m_PartitionID);
			return;
		}
		throw new InvalidOperationException();
	}

	private void EnsurePersonalSiteSettings()
	{
		if (m_PersonalSiteFormat != SiteNameFormat.UNKNOWN && m_PersonalSiteInclusion.Length != 0)
		{
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		if (m_UserProfileApplication == null && m_UserProfileApplicationProxy == null)
		{
			throw new InvalidOperationException();
		}
		string dbSchema;
		SqlSession sqlSession = ((m_UserProfileApplication != null) ? m_UserProfileApplication.GetProfileDatabaseSqlSession(m_PartitionID, out dbSchema) : m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_PartitionID, out dbSchema));
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetPersonalSiteInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
		try
		{
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			sqlDataReader.Read();
			m_PersonalSiteInclusion = (string)sqlDataReader["Inclusion"];
			m_bIsMLSEnabled = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeBool(sqlDataReader["EnableMLS"]);
			short num = (short)sqlDataReader["NameFormat"];
			m_PersonalSiteFormat = (SiteNameFormat)((num <= 0 || num > 3) ? 1 : num);
			if (sqlDataReader["SiteReader"] == DBNull.Value)
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append(AdvApi.LookupAccountByStringSid("S-1-5-11"));
				stringBuilder.Append(',');
				SPClaim claim = SPAllUserClaimProvider.CreateAuthenticatedUserClaim(authenticated: true);
				stringBuilder.Append(SPClaimProviderManager.Local.EncodeClaim(claim));
				m_strReaders = stringBuilder.ToString();
			}
			else
			{
				m_strReaders = (string)sqlDataReader["SiteReader"];
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1647933302u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.EnsurePersonalSiteSettings() Exception: {0}", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs3"));
		}
	}

	internal void CommitPersonalSiteSettings(string strCanonicalMySitePortalUrl, string strInclusion, SiteNameFormat nameFormat, string strReaders, bool langOption)
	{
		DemandAdministrationAccess(ManageRights);
		SPUtility.ValidateFormDigest();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			if (m_UserProfileApplication == null && m_UserProfileApplicationProxy == null)
			{
				throw new InvalidOperationException();
			}
			string dbSchema;
			SqlSession sqlSession = ((m_UserProfileApplication != null) ? m_UserProfileApplication.GetProfileDatabaseSqlSession(m_PartitionID, out dbSchema) : m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_PartitionID, out dbSchema));
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_UpdatePersonalSiteInfo");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
			sqlCommand.Parameters.Add("@CanonicalMySitePortalUrl", SqlDbType.NVarChar, 2084).Value = strCanonicalMySitePortalUrl;
			sqlCommand.Parameters.Add("@Inclusion", SqlDbType.NVarChar, 300).Value = strInclusion.TrimStart('/').TrimEnd('/');
			sqlCommand.Parameters.Add("@NameFormat", SqlDbType.SmallInt).Value = (int)nameFormat;
			sqlCommand.Parameters.Add("@SiteReader", SqlDbType.NVarChar).Value = strReaders;
			sqlCommand.Parameters.Add("@EnableMLS", SqlDbType.Bit).Value = langOption;
			try
			{
				sqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1647933303u, ULSCat.msoulscat_userprofilemanager_cs, ULSTraceLevel.High, "PersonalSiteConfiguration.CommitPersonalSiteSettings() Exception: {0}", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs3"));
			}
		}
		ClearPartitionPropertiesCache();
	}

	internal static Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration(userProfileApplicationProxy, partitionID);
	}

	public static bool MySiteSecondaryAdminFlightOn()
	{
		return VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.MySiteSecondaryAdmin);
	}
}
