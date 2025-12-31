using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Search.PortalCrawl;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserProfileCrawlManager : ISPSSiteCrawl
{
	private bool m_bInit;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private Guid m_partitionID;

	private Hashtable m_AliasURL;

	private int mySiteHostCompatibilityVersion;

	private Guid PartitionID => m_partitionID;

	private void _Init()
	{
		m_AliasURL = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		m_AliasURL.Add("urn:schemas-microsoft-com:sharepoint:portal:profile:PreferredName", "urn:schemas-microsoft-com:sharepoint:portal:profile:PreferredName");
		m_AliasURL.Add("urn:schemas-microsoft-com:sharepoint:portal:profile:UserName", "urn:schemas-microsoft-com:sharepoint:portal:profile:PreferredName");
		m_bInit = true;
	}

	private void ProcessProperties(SqlDataReader sqlrecords, ArrayList ProfileDetail, int profileSubtypeID, out bool isPeopleListPublic)
	{
		isPeopleListPublic = false;
		PropertyDataTypeCollection propertyDataTypeCollection = PropertyDataTypeCollection.Get(m_userProfileApplicationProxy, m_partitionID);
		ProfileSubtypeManager profileSubtypeManager = ProfileSubtypeManager.Get(m_userProfileApplicationProxy, m_partitionID);
		ProfileSubtype profileSubtype = ProfileBase.GetProfileSubtype(profileSubtypeManager, profileSubtypeID, ProfileType.User);
		ProfilePropertyManager profilePropertyManager = ProfilePropertyManager.Get(m_userProfileApplicationProxy, m_partitionID);
		ProfileSubtypePropertyManager profileSubtypeProperties = profilePropertyManager.GetProfileSubtypeProperties(profileSubtype.Name);
		long num = -1L;
		ProfileSubtypeProperty profileSubtypeProperty = null;
		PropertyDataType propertyDataType = null;
		SPSPropValue sPSPropValue = null;
		List<Guid> list = new List<Guid>();
		SPSPropValue sPSPropValue2 = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.DAV_BESTBETS, SPSPropertyType.TypeMultiValue);
		string lastName = string.Empty;
		string firstName = string.Empty;
		string text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(m_userProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, m_partitionID));
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		while (sqlrecords.Read())
		{
			long @int = sqlrecords.GetInt64(0);
			if (@int != num)
			{
				num = @int;
				FinalizePropertyProcessing(ProfileDetail, profileSubtypeProperty, sPSPropValue, list);
				profileSubtypeProperty = null;
				ProfileSubtypeProperty propertyById = profileSubtypeProperties.GetPropertyById(@int);
				if (propertyById == null)
				{
					continue;
				}
				if (string.CompareOrdinal(propertyById.Name, "SPS-PrivacyPeople") == 0)
				{
					object obj = sqlrecords[2];
					if (obj != null)
					{
						try
						{
							isPeopleListPublic = (bool)obj;
						}
						catch (InvalidCastException)
						{
						}
					}
				}
				if (!IsSearchableProperty(propertyById))
				{
					continue;
				}
				propertyDataType = propertyDataTypeCollection[propertyById.CoreProperty.Type];
				string sqlType = propertyDataType.SqlType;
				if ((propertyById.Name != "UserProfile_GUID" && propertyById.Name != "msOnline-ObjectId" && sqlType.Equals("uniqueidentifier", StringComparison.OrdinalIgnoreCase)) || sqlType.Equals("varbinary", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				SPSPropertyType sPSPropertyType;
				if (propertyById.CoreProperty.IsMultivalued)
				{
					sPSPropertyType = SPSPropertyType.TypeMultiValue;
				}
				else
				{
					sPSPropertyType = GetSPSPropertyType(sqlType);
					if (sPSPropertyType == SPSPropertyType.TypeMultiValue)
					{
						continue;
					}
				}
				sPSPropValue = new SPSPropValue(propertyById.URI, sPSPropertyType);
				profileSubtypeProperty = propertyById;
			}
			else if (profileSubtypeProperty == null)
			{
				continue;
			}
			if (profileSubtypeProperty.UserOverridePrivacy)
			{
				Privacy privacy = (sqlrecords.IsDBNull(1) ? Privacy.NotSet : ((Privacy)sqlrecords.GetInt32(1)));
				if ((profileSubtypeProperty.DefaultPrivacy != Privacy.Public || privacy != Privacy.NotSet) && privacy != Privacy.Public)
				{
					continue;
				}
			}
			string uRI = profileSubtypeProperty.URI;
			object obj2 = FixPropertyValue(profileSubtypeProperty, propertyDataType, sqlrecords[2], text);
			if (obj2 == null)
			{
				continue;
			}
			if (profileSubtypeProperty.CoreProperty.IsTaxonomic)
			{
				list.Add((Guid)obj2);
				continue;
			}
			if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos && (profileSubtypeProperty.Name == "PictureURL" || profileSubtypeProperty.Name == "SPS-PictureTimestamp" || profileSubtypeProperty.Name == "SPS-PicturePlaceholderState" || profileSubtypeProperty.Name == "SPS-PictureExchangeSyncState"))
			{
				dictionary[profileSubtypeProperty.Name] = obj2;
				continue;
			}
			if (sPSPropValue.GetPropertyType() == SPSPropertyType.TypeMultiValue)
			{
				sPSPropValue.AddMultiValue(obj2.ToString());
			}
			else
			{
				sPSPropValue.SetSingleValue(obj2);
			}
			if (m_AliasURL.Contains(uRI))
			{
				sPSPropValue2.AddMultiValue(obj2.ToString());
			}
			if (uRI.Equals("urn:schemas-microsoft-com:sharepoint:portal:profile:FirstName", StringComparison.OrdinalIgnoreCase))
			{
				firstName = obj2.ToString();
			}
			else if (uRI.Equals("urn:schemas-microsoft-com:sharepoint:portal:profile:LastName", StringComparison.OrdinalIgnoreCase))
			{
				lastName = obj2.ToString();
			}
			else
			{
				if (!uRI.Equals("urn:schemas-microsoft-com:sharepoint:portal:profile:AccountName", StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				string keyOrValueToEncode = obj2.ToString();
				string text2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetUserProfileURL(m_userProfileApplicationProxy, m_partitionID, "?accountname=", obj2.ToString());
				if (!string.IsNullOrEmpty(text2))
				{
					if (text2[0] == '/')
					{
						text2 = text + text2;
					}
					SPSPropValue sPSPropValue3 = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.DAV_HREF, SPSPropertyType.TypeString);
					sPSPropValue3.SetSingleValue(text2);
					ProfileDetail.Add(sPSPropValue3);
				}
				SPSPropValue sPSPropValue4 = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_ProfileHierarchyViewUrl, SPSPropertyType.TypeString);
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append(text);
				stringBuilder.Append('/');
				stringBuilder.Append("OrganizationView.aspx");
				stringBuilder.Append("?ProfileType=User&accountname=");
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode));
				sPSPropValue4.SetSingleValue(stringBuilder.ToString());
				ProfileDetail.Add(sPSPropValue4);
			}
		}
		FinalizePropertyProcessing(ProfileDetail, profileSubtypeProperty, sPSPropValue, list);
		AddToProfileDetail(ProfileDetail, sPSPropValue2);
		SPSPropValue sPSPropValue5 = CreateCombinedName(firstName, lastName);
		if (sPSPropValue5 != null)
		{
			ProfileDetail.Add(sPSPropValue5);
		}
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos)
		{
			SPSPropValue sPSPropValue6 = CreatePictureUrl(dictionary);
			if (sPSPropValue6 != null)
			{
				ProfileDetail.Add(sPSPropValue6);
			}
		}
	}

	private static bool IsSearchableProperty(ProfileSubtypeProperty prop)
	{
		if (prop.PrivacyPolicy == PrivacyPolicy.Disabled)
		{
			return false;
		}
		if (!prop.CoreProperty.IsSearchable)
		{
			return false;
		}
		if (prop.CoreProperty.IsAuxiliary)
		{
			return false;
		}
		if (!prop.UserOverridePrivacy && prop.DefaultPrivacy != Privacy.Public)
		{
			return false;
		}
		return true;
	}

	private static object FixPropertyValue(ProfileSubtypeProperty prop, PropertyDataType dataType, object val, string uriStart)
	{
		if (val == null || val == DBNull.Value)
		{
			return null;
		}
		if (dataType.Name.Equals("date time", StringComparison.OrdinalIgnoreCase))
		{
			return ((DateTime)val).ToUniversalTime();
		}
		if (prop.Name == "UserProfile_GUID" || prop.Name == "msOnline-ObjectId")
		{
			return val.ToString();
		}
		string text = val as string;
		if (text == null)
		{
			return val;
		}
		if (dataType.IsHTML)
		{
			text = text.Replace("<p>", "<p> ").Replace("<br>", "<br> ").Replace("<li>", "<li> ");
			text = SafeHtmlWrapper.StripHtmlToPlainText(text, includingNbsp: true, includingNCR: false);
		}
		text = text.Trim();
		if (text.Length == 0)
		{
			return null;
		}
		if (prop.Name == "PersonalSpace")
		{
			if (text.Equals("SPSSITEERROR", StringComparison.OrdinalIgnoreCase))
			{
				return null;
			}
			val = uriStart + text;
		}
		return text;
	}

	private void FinalizePropertyProcessing(ArrayList ProfileDetail, ProfileSubtypeProperty prop, SPSPropValue PropValue, List<Guid> termValues)
	{
		if (prop == null)
		{
			return;
		}
		if (termValues.Count > 0)
		{
			TermCollection termCollection;
			try
			{
				TermSet termSet = prop.CoreProperty.TermSet;
				termCollection = ((termSet == null) ? prop.UserProfileApplicationProxy.GetTaxonomySession(prop.PartitionID).GetTerms(termValues.ToArray()) : termSet.TermStore.GetTerms(termValues.ToArray()));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1664579895u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SPSGetItem(): fail to retrieve terms for taxonomic property. Exception {0}.", ex);
				if (ex is StackOverflowException || ex is AccessViolationException || ex is AppDomainUnloadedException || ex is ThreadAbortException || ex is SecurityException || ex is SEHException)
				{
					throw;
				}
				return;
			}
			finally
			{
				termValues.Clear();
			}
			int lcid = ((SPContext.Current.Web.Locale == null) ? m_userProfileApplicationProxy.InstalledDefaultLanguage : SPContext.Current.Web.Locale.LCID);
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(prop.Name);
			stringBuilder.Append("|");
			string value = prop.CoreProperty.DisplayNameLocalized[lcid];
			if (string.IsNullOrEmpty(value))
			{
				value = prop.DisplayName;
			}
			stringBuilder.Append(value);
			stringBuilder.Append("|");
			int length = stringBuilder.Length;
			foreach (Term item in termCollection)
			{
				stringBuilder.Length = length;
				stringBuilder.Append(item.TermSet.TermStore.Id);
				stringBuilder.Append("|");
				stringBuilder.Append(item.TermSet.Id);
				stringBuilder.Append("|");
				stringBuilder.Append(item.Id);
				stringBuilder.Append("|");
				stringBuilder.Append(item.GetEffectiveDefaultLabel(lcid));
				if (PropValue.GetPropertyType() == SPSPropertyType.TypeMultiValue)
				{
					PropValue.AddMultiValue(stringBuilder.ToString());
				}
				else
				{
					PropValue.SetSingleValue(stringBuilder.ToString());
				}
			}
		}
		AddToProfileDetail(ProfileDetail, PropValue);
	}

	private static void AddToProfileDetail(ArrayList ProfileDetail, SPSPropValue PropValue)
	{
		if (PropValue.GetPropertyType() == SPSPropertyType.TypeMultiValue)
		{
			if (PropValue.GetPropertyMultiValue().Count > 0)
			{
				ProfileDetail.Add(PropValue);
			}
		}
		else if (PropValue.GetPropertySingleValue() != null)
		{
			ProfileDetail.Add(PropValue);
		}
	}

	private static SPSPropertyType GetSPSPropertyType(string strType)
	{
		switch (strType)
		{
		case "nvarchar":
		case "uniqueidentifier":
			return SPSPropertyType.TypeString;
		case "datetime":
		case "smalldatetime":
			return SPSPropertyType.TypeDateTime;
		case "float":
			return SPSPropertyType.TypeFloat;
		case "int":
			return SPSPropertyType.TypeInt32;
		case "bigint":
			return SPSPropertyType.TypeInt64;
		case "bit":
			return SPSPropertyType.TypeBoolean;
		default:
			return SPSPropertyType.TypeMultiValue;
		}
	}

	private static SPSPropValue CreateCombinedName(string firstName, string lastName)
	{
		SPSPropValue sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_CombinedName, SPSPropertyType.TypeMultiValue);
		if (!string.IsNullOrEmpty(firstName) && !string.IsNullOrEmpty(lastName))
		{
			sPSPropValue.AddMultiValue(firstName + " " + lastName);
			sPSPropValue.AddMultiValue(lastName + " " + firstName);
			sPSPropValue.AddMultiValue(firstName + lastName);
			sPSPropValue.AddMultiValue(lastName + firstName);
		}
		else if (!string.IsNullOrEmpty(firstName))
		{
			sPSPropValue.AddMultiValue(firstName);
		}
		else if (!string.IsNullOrEmpty(lastName))
		{
			sPSPropValue.AddMultiValue(lastName);
		}
		else
		{
			sPSPropValue = null;
		}
		return sPSPropValue;
	}

	private static SPSPropValue CreatePictureUrl(Dictionary<string, object> pictureProperties)
	{
		SPSPropValue sPSPropValue = null;
		string pictureUrl = (pictureProperties.ContainsKey("PictureURL") ? (pictureProperties["PictureURL"] as string) : null);
		string pictureTimestamp = (pictureProperties.ContainsKey("SPS-PictureTimestamp") ? (pictureProperties["SPS-PictureTimestamp"] as string) : null);
		int picturePlaceholderState = (pictureProperties.ContainsKey("SPS-PicturePlaceholderState") ? ((int)pictureProperties["SPS-PicturePlaceholderState"]) : 0);
		string validatedPictureUrlWithParameters = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetValidatedPictureUrlWithParameters(pictureUrl, pictureTimestamp, picturePlaceholderState);
		if (!string.IsNullOrEmpty(validatedPictureUrlWithParameters))
		{
			sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_PictureUrl, SPSPropertyType.TypeString);
			sPSPropValue.SetSingleValue(validatedPictureUrlWithParameters);
		}
		return sPSPropValue;
	}

	private static void ProcessPublicMemberships(SqlDataReader sqlrecords, ArrayList ProfileDetail)
	{
		SPSPropValue sPSPropValue = null;
		try
		{
			if (!sqlrecords.NextResult())
			{
				return;
			}
			while (sqlrecords.Read())
			{
				if (sPSPropValue == null)
				{
					sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_QuickLinks, SPSPropertyType.TypeMultiValue);
				}
				string text = ((sqlrecords["QuickLink"] == DBNull.Value) ? null : ((string)sqlrecords["QuickLink"]));
				long num = ((sqlrecords["MemberCount"] == DBNull.Value) ? (-1) : ((long)sqlrecords["MemberCount"]));
				if (!string.IsNullOrEmpty(text))
				{
					if (num > -1)
					{
						text = num.ToString(CultureInfo.InvariantCulture) + "|" + text;
					}
					sPSPropValue.AddMultiValue(text);
				}
			}
			if (sPSPropValue != null)
			{
				ProfileDetail.Add(sPSPropValue);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869052024u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SpsGetItem() Failed while processing user memberships: {0}.", ex);
		}
	}

	private static void ProcessMultiloginAccountNames(SqlDataReader sqlReader, ArrayList ProfileDetail)
	{
		try
		{
			if (!sqlReader.NextResult())
			{
				return;
			}
			SPSPropValue sPSPropValue = null;
			while (sqlReader.Read())
			{
				if (sPSPropValue == null)
				{
					sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_SlaveAccounts, SPSPropertyType.TypeMultiValue);
				}
				string strValue = sqlReader.GetString(0);
				sPSPropValue.AddMultiValue(strValue);
			}
			if (sPSPropValue != null)
			{
				ProfileDetail.Add(sPSPropValue);
			}
		}
		catch (Exception ex)
		{
			Microsoft.Office.Server.Audience.AudienceJobClass._Log("ProfileCrawl: ProcessMultiloginAccountNames encountered an exception. StartTime={0}, Error={1}.", DateTime.Now, ex.ToString());
		}
	}

	private void ProcessAdditionalMetadata(long RecordId, SqlDataReader sqlReader, ArrayList ProfileDetail, bool isPeopleListPublic)
	{
		try
		{
			if (!sqlReader.NextResult())
			{
				throw new Microsoft.Office.Server.UserProfiles.ProfileCrawlException(StringResourceManager.GetString("Exception_userprofilecrawlmanager_cs0"));
			}
			int num = 1;
			bool flag = false;
			bool flag2 = false;
			SPSPropValue sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_Colleagues, SPSPropertyType.TypeMultiValue);
			SPSPropValue sPSPropValue2 = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_ColleaguesNonPublic, SPSPropertyType.TypeMultiValue);
			while (sqlReader.Read())
			{
				string strValue = sqlReader.GetGuid(0).ToString("B", CultureInfo.InvariantCulture);
				if ((mySiteHostCompatibilityVersion >= 15) ? isPeopleListPublic : (sqlReader.GetInt32(1) == num))
				{
					sPSPropValue.AddMultiValue(strValue);
					flag = true;
				}
				else
				{
					sPSPropValue2.AddMultiValue(strValue);
					flag2 = true;
				}
			}
			if (flag)
			{
				ProfileDetail.Add(sPSPropValue);
			}
			if (flag2)
			{
				ProfileDetail.Add(sPSPropValue2);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(896950897u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SpsGetItem() Failed while processing additional user metadata for private colleagues (ItemId = '{0}'): {1}.", RecordId, ex);
		}
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
		{
			return;
		}
		try
		{
			ProcessTags(RecordId, ProfileDetail);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(896950903u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SpsGetItem() Failed while processing additional user metadata for social tags (ItemId = '{0}'): {1}.", RecordId, ex2);
		}
	}

	private void ProcessTags(long recordId, ArrayList ProfileDetail)
	{
		SocialTagManager socialTagManager = new SocialTagManager(m_userProfileApplicationProxy, m_partitionID);
		checked
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForUser");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = recordId;
			sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = false;
			using SqlDataReader sqlDataReader = m_userProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (!sqlDataReader.HasRows)
			{
				return;
			}
			int ordinal = sqlDataReader.GetOrdinal("Url");
			int ordinal2 = sqlDataReader.GetOrdinal("TermID");
			bool flag = false;
			int installedDefaultLanguage = m_userProfileApplicationProxy.InstalledDefaultLanguage;
			List<Guid> list = new List<Guid>();
			List<string> list2 = new List<string>();
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(ordinal2));
				list2.Add(sqlDataReader.GetString(ordinal));
			}
			Term[] termsForTermIDs = socialTagManager.GetTermsForTermIDs(list.ToArray());
			SPSPropValue sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_SocialTagTextUrl, SPSPropertyType.TypeMultiValue);
			for (int i = 0; i < termsForTermIDs.Length; i++)
			{
				Term term = termsForTermIDs[i];
				if (term != null)
				{
					Uri deserializedUrl = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(list2[i]));
					flag = true;
					sPSPropValue.AddMultiValue(GetSerializedTerm(term, installedDefaultLanguage));
					sPSPropValue.AddMultiValue(deserializedUrl.AbsoluteUri);
				}
			}
			if (flag)
			{
				sPSPropValue.SetPropertyLCID((uint)installedDefaultLanguage);
				ProfileDetail.Add(sPSPropValue);
			}
		}
	}

	private static string GetSerializedTerm(Term term, int lcid)
	{
		return term.Id.ToString("D") + "|" + term.TermStore.Id.ToString("D") + "|" + term.Name;
	}

	private void CanAccess()
	{
		m_userProfileApplicationProxy.DemandAdministrationAccess(Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.CrawlPeopleData);
	}

	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public UserProfileCrawlManager(ServerContext serverContext)
		: this(serverContext?.ServiceContext)
	{
	}

	public UserProfileCrawlManager(SPServiceContext serviceContext)
	{
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_userProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		mySiteHostCompatibilityVersion = m_userProfileApplicationProxy.GetMySiteHostCompatibilityLevel(partitionID);
		m_bInit = false;
	}

	public ArrayList SPSEnumerateBuckets()
	{
		CanAccess();
		if (!m_bInit)
		{
			_Init();
		}
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.PROFILE_EnumProfileBuckets);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			ArrayList arrayList = null;
			while (sqlDataReader.Read())
			{
				if (arrayList == null)
				{
					arrayList = new ArrayList();
				}
				arrayList.Add(new SPSBucket(((int)sqlDataReader["BucketID"]).ToString(NumberFormatInfo.InvariantInfo), (int)sqlDataReader["BucketDeleteCount"], (DateTime)sqlDataReader["BucketLastModTime"]));
			}
			return arrayList;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869052025u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SPSEnumerateBuckets() Exception: {0}.", ex);
			throw new Microsoft.Office.Server.UserProfiles.ProfileCrawlException(StringResourceManager.GetString("Exception_userprofilecrawlmanager_cs0"));
		}
	}

	public ArrayList SPSEnumerateItems(string strBucketId)
	{
		CanAccess();
		if (string.IsNullOrEmpty(strBucketId))
		{
			throw new ArgumentNullException("strBucketId");
		}
		int num = Convert.ToInt32(strBucketId, NumberFormatInfo.InvariantInfo);
		if (num < 0)
		{
			throw new ArgumentOutOfRangeException("strBucketId");
		}
		if (!m_bInit)
		{
			_Init();
		}
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.PROFILE_EnumProfileInBucket);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@BucketID", SqlDbType.Int).Value = num;
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			ArrayList arrayList = null;
			while (sqlDataReader.Read())
			{
				if (arrayList == null)
				{
					arrayList = new ArrayList();
				}
				arrayList.Add(new SPSItem(((long)sqlDataReader["RecordID"]).ToString(NumberFormatInfo.InvariantInfo), (DateTime)sqlDataReader["LastUpdate"]));
			}
			return arrayList;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869052026u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SPSEnumerateItems(Bucket = {0}) Exception: {1}.", strBucketId, ex);
			throw new Microsoft.Office.Server.UserProfiles.ProfileCrawlException(StringResourceManager.GetString("Exception_userprofilecrawlmanager_cs0"));
		}
	}

	public ArrayList SPSGetBucket(string strBucketId)
	{
		CanAccess();
		if (string.IsNullOrEmpty(strBucketId))
		{
			throw new ArgumentNullException("strBucketId");
		}
		int num;
		try
		{
			num = Convert.ToInt32(strBucketId, NumberFormatInfo.InvariantInfo);
		}
		catch
		{
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("ProfileCrawl: SPSGetBucket error: input is not an interger. StartTime={0}, input={1} ", DateTime.Now, strBucketId);
			throw;
		}
		if (num < 0)
		{
			throw new ArgumentOutOfRangeException("strBucketId");
		}
		if (!m_bInit)
		{
			_Init();
		}
		ArrayList arrayList = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.PROFILE_EnumProfileBuckets);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				if ((int)sqlDataReader["BucketID"] == num)
				{
					if (arrayList == null)
					{
						arrayList = new ArrayList();
					}
					SPSPropValue sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.DAV_LASTMODIFIED, SPSPropertyType.TypeDateTime);
					sPSPropValue.SetSingleValue((DateTime)sqlDataReader["BucketLastModTime"]);
					arrayList.Add(sPSPropValue);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869052257u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SPSGetBucket(Item = {0}) Exception: {1}.", strBucketId, ex);
			throw new Microsoft.Office.Server.UserProfiles.ProfileCrawlException(StringResourceManager.GetString("Exception_userprofilecrawlmanager_cs0"));
		}
		if (arrayList == null)
		{
			ULS.SendTraceTag(1869052258u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileCrawl.SPSGetBucket(Item = {0}) Exception: Bucket does not exist.", strBucketId);
			throw new Microsoft.Office.Server.UserProfiles.ProfileCrawlNotExistException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_userprofilecrawlmanager_cs1"), new object[2]
			{
				strBucketId.ToString(),
				DateTime.Now
			}));
		}
		return arrayList;
	}

	public ArrayList SPSGetItem(string strItemId)
	{
		CanAccess();
		if (string.IsNullOrEmpty(strItemId))
		{
			throw new ArgumentNullException("strItemId");
		}
		long num;
		try
		{
			num = Convert.ToInt64(strItemId, NumberFormatInfo.InvariantInfo);
		}
		catch (Exception)
		{
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("ProfileCrawl: SPSGetItem error: input is not an integer. StartTime={0}, input={1} ", DateTime.Now, strItemId);
			throw;
		}
		if (num <= 0)
		{
			throw new ArgumentOutOfRangeException("strItemId");
		}
		if (!m_bInit)
		{
			_Init();
		}
		ArrayList arrayList = new ArrayList();
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.PROFILE_EnumProfileRecords);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = num;
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			sqlDataReader.Read();
			int @int = sqlDataReader.GetInt32(0);
			int int2 = sqlDataReader.GetInt32(1);
			DateTime dateTime = sqlDataReader.GetDateTime(2);
			sqlDataReader.NextResult();
			SPSPropValue sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.DAV_CONTENTCLASS, SPSPropertyType.TypeString);
			sPSPropValue.SetSingleValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.DAV_CONTENTCLASS_VALUE);
			arrayList.Add(sPSPropValue);
			sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.DAV_LASTMODIFIED, SPSPropertyType.TypeDateTime);
			sPSPropValue.SetSingleValue(dateTime);
			arrayList.Add(sPSPropValue);
			sPSPropValue = new SPSPropValue(Microsoft.Office.Server.UserProfiles.UserProfileCrawlGlobal.URI_LevelToTop, SPSPropertyType.TypeInt32);
			sPSPropValue.SetSingleValue(int2);
			arrayList.Add(sPSPropValue);
			ProcessProperties(sqlDataReader, arrayList, @int, out var isPeopleListPublic);
			ProcessMultiloginAccountNames(sqlDataReader, arrayList);
			ProcessPublicMemberships(sqlDataReader, arrayList);
			ProcessAdditionalMetadata(num, sqlDataReader, arrayList, isPeopleListPublic);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1869052259u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SpsGetItem() Exception (ItemId = '{0}'): {1}.", strItemId, ex2);
			throw new Microsoft.Office.Server.UserProfiles.ProfileCrawlException(StringResourceManager.GetString("Exception_userprofilecrawlmanager_cs0"));
		}
		if (arrayList == null)
		{
			ULS.SendTraceTag(1869052260u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileCrawl.SpsGetItem() Exception (ItemId = '{0}'): empty profile content.", strItemId);
			throw new Microsoft.Office.Server.UserProfiles.ProfileCrawlNotExistException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_userprofilecrawlmanager_cs2"), new object[2]
			{
				strItemId.ToString(),
				DateTime.Now
			}));
		}
		return arrayList;
	}
}
