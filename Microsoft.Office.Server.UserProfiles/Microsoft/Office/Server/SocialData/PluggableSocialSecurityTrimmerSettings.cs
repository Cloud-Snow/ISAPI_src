using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.Office.Server.SocialData;

internal sealed class PluggableSocialSecurityTrimmerSettings
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_PartitionID;

	private bool? m_TrimmerEnabled;

	private List<Uri> m_UrlsToTrim;

	private List<Uri> m_UrlsToAllow;

	internal bool TrimmerDisabled
	{
		get
		{
			if (m_TrimmerEnabled.HasValue)
			{
				return !m_TrimmerEnabled.Value;
			}
			return false;
		}
	}

	internal bool TrimmerCustomized => !m_TrimmerEnabled.HasValue;

	internal List<Uri> UrlsToTrim => m_UrlsToTrim;

	internal List<Uri> UrlsToAllow => m_UrlsToAllow;

	private PluggableSocialSecurityTrimmerSettings(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_PartitionID = partitionID;
		InitializeSettings();
	}

	internal static Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings GetSettings(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmerSettings(userProfileApplicationProxy, partitionID);
	}

	internal bool UrlShouldBeTrimmed(Uri url)
	{
		if (TrimmerCustomized)
		{
			if (!IsUrlToAllow(url))
			{
				return IsUrlToTrim(url);
			}
			return false;
		}
		return true;
	}

	private bool IsUrlToAllow(Uri url)
	{
		return IsUrlChild(url, m_UrlsToAllow);
	}

	private bool IsUrlToTrim(Uri url)
	{
		return IsUrlChild(url, m_UrlsToTrim);
	}

	private bool IsUrlChild(Uri urlChild, List<Uri> urls)
	{
		string absoluteUri = urlChild.AbsoluteUri;
		foreach (Uri url in urls)
		{
			if (absoluteUri.StartsWith(url.AbsoluteUri, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	private static bool IsDeprecationFlightingOn()
	{
		return VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation);
	}

	private void InitializeSettings()
	{
		m_TrimmerEnabled = true;
		m_UrlsToTrim = new List<Uri>();
		m_UrlsToAllow = new List<Uri>();
		if (IsDeprecationFlightingOn())
		{
			ULS.SendTraceTag(6623963u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Deprecation on the security trimming option is ON for PluggableSocialSecurityTrimmerSettings::InitializeSettings");
			return;
		}
		using (SqlCommand sqlCommand = new SqlCommand("proc_Social_GetSecurityTrimmerEnabled"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@securityTrimmerEnabled", SqlDbType.Bit);
			sqlParameter.Direction = ParameterDirection.Output;
			m_UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
			m_TrimmerEnabled = ((sqlParameter.Value == DBNull.Value) ? ((bool?)null) : new bool?((bool)sqlParameter.Value));
		}
		List<string> list = new List<string>();
		List<string> list2 = new List<string>();
		using (SqlCommand sqlCommand2 = new SqlCommand("proc_Social_GetSecurityTrimUrls"))
		{
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
			sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = m_UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand2);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("AlwaysAllow");
				while (sqlDataReader.Read())
				{
					string item = sqlDataReader.GetString(ordinal);
					if (sqlDataReader.GetBoolean(ordinal2))
					{
						list2.Add(item);
					}
					else
					{
						list.Add(item);
					}
				}
			}
		}
		list.Sort();
		list2.Sort();
		m_UrlsToTrim = list.ConvertAll((string url) => new Uri(url));
		m_UrlsToAllow = list2.ConvertAll((string url) => new Uri(url));
	}

	private void SetTrimmerEnabled(bool? trimmerEnabled)
	{
		if (IsDeprecationFlightingOn())
		{
			ULS.SendTraceTag(6623964u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Deprecation on the security trimming option is ON for PluggableSocialSecurityTrimmerSettings::SetTrimmerEnabled");
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand("proc_Social_SetSecurityTrimmerEnabled");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@securityTrimmerEnabled", SqlDbType.Bit);
		if (trimmerEnabled.HasValue)
		{
			sqlParameter.Value = trimmerEnabled.Value;
		}
		else
		{
			sqlParameter.Value = DBNull.Value;
		}
		m_UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	private void RemoveUrl(string url, bool alwaysAllow)
	{
		if (IsDeprecationFlightingOn())
		{
			ULS.SendTraceTag(6623965u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Deprecation on the security trimming option is ON for PluggableSocialSecurityTrimmerSettings::RemoveUrl");
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand("proc_Social_RemoveSecurityTrimUrl");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url;
		sqlCommand.Parameters.Add("@alwaysAllow", SqlDbType.Bit).Value = alwaysAllow;
		m_UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	private void AddUrl(string url, bool alwaysAllow)
	{
		if (IsDeprecationFlightingOn())
		{
			ULS.SendTraceTag(6623966u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Deprecation on the security trimming option is ON for PluggableSocialSecurityTrimmerSettings::AddUrl");
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand("proc_Social_AddSecurityTrimUrl");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url;
		sqlCommand.Parameters.Add("@alwaysAllow", SqlDbType.Bit).Value = alwaysAllow;
		m_UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void UpdateSettings(bool? trimmerEnabled, List<Uri> urlsToTrim, List<Uri> urlsToAllow)
	{
		if (IsDeprecationFlightingOn())
		{
			ULS.SendTraceTag(6623967u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Deprecation on the security trimming option is ON for PluggableSocialSecurityTrimmerSettings::UpdateSettings");
			return;
		}
		if (urlsToTrim == null)
		{
			throw new ArgumentNullException("urlsToTrim");
		}
		if (urlsToAllow == null)
		{
			throw new ArgumentNullException("urlsToAllow");
		}
		m_UserProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageSocialData);
		try
		{
			SetTrimmerEnabled(trimmerEnabled);
			List<string> list = urlsToTrim.ConvertAll((Uri url) => url.AbsoluteUri);
			List<string> list2 = m_UrlsToTrim.ConvertAll((Uri url) => url.AbsoluteUri);
			foreach (string item in list2)
			{
				if (!list.Contains(item))
				{
					RemoveUrl(item, alwaysAllow: false);
				}
			}
			foreach (string item2 in list)
			{
				if (!list2.Contains(item2))
				{
					AddUrl(item2, alwaysAllow: false);
				}
			}
			List<string> list3 = urlsToAllow.ConvertAll((Uri url) => url.AbsoluteUri);
			List<string> list4 = m_UrlsToAllow.ConvertAll((Uri url) => url.AbsoluteUri);
			foreach (string item3 in list4)
			{
				if (!list3.Contains(item3))
				{
					RemoveUrl(item3, alwaysAllow: true);
				}
			}
			foreach (string item4 in list3)
			{
				if (!list4.Contains(item4))
				{
					AddUrl(item4, alwaysAllow: true);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2487247u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "PluggableSocialSecurityTrimmerSettings.UpdateSettings() - Pluggable Social Security Trimmers persist to SocialDB failed. Error: '{0}'", ex.ToString());
			throw;
		}
		finally
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy.ClearPluggableSocialSecurityTrimmerSettingsCache(m_UserProfileApplicationProxy, m_PartitionID);
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(m_UserProfileApplicationProxy, m_PartitionID);
		}
	}
}
