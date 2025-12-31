using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Contains methods and properties used to manipulate social tag data. </summary>
[Obsolete("This class is deprecated")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialTagManager : SocialDataManager
{
	private TaxonomySession m_TaxonomySession;

	private bool m_UseLazyTermBinding;

	/// <summary>Gets the TaxonomySession associated with this SocialTagManager object. </summary>
	[Obsolete("This proeprty is obsolete")]
	public TaxonomySession TaxonomySession => m_TaxonomySession;

	internal bool UseLazyTermBinding
	{
		get
		{
			return m_UseLazyTermBinding;
		}
		set
		{
			m_UseLazyTermBinding = value;
		}
	}

	/// <summary>Initializes a new instance of the SocialTagManager class.</summary>
	public SocialTagManager()
		: this(SPServiceContext.Current)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
	}

	/// <summary>Initializes a new instance of the SocialTagManager class using the specified service context.</summary>
	/// <param name="serviceContext"></param>
	public SocialTagManager(SPServiceContext serviceContext)
		: base(serviceContext)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
		m_TaxonomySession = base.UserProfileApplicationProxy.GetTaxonomySession(serviceContext);
	}

	internal SocialTagManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
		m_TaxonomySession = base.UserProfileApplicationProxy.GetTaxonomySession(partitionID);
	}

	private Term GetTermForKeyword(string keyword)
	{
		if (keyword == null)
		{
			throw new ArgumentNullException("keyword");
		}
		TermStore defaultKeywordsTermStore = TaxonomySession.DefaultKeywordsTermStore;
		if (defaultKeywordsTermStore == null || defaultKeywordsTermStore.KeywordsTermSet == null)
		{
			return null;
		}
		keyword = keyword.Trim();
		foreach (Term term in defaultKeywordsTermStore.KeywordsTermSet.GetTerms(keyword, trimUnavailable: true))
		{
			if (term.IsAvailableForTagging)
			{
				return term;
			}
		}
		return null;
	}

	private Term EnsureTermForKeyword(string keyword)
	{
		Term termForKeyword = GetTermForKeyword(keyword);
		if (termForKeyword != null)
		{
			return termForKeyword;
		}
		TermStore defaultKeywordsTermStore = TaxonomySession.DefaultKeywordsTermStore;
		if (defaultKeywordsTermStore == null || defaultKeywordsTermStore.KeywordsTermSet == null)
		{
			ULS.SendTraceTag(1718903605u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "SocialTagManager: Current Taxonomy DefaultKeywordsTermStore or KeywordsTermSet unavailable. Ensure the ManagedMetadataServiceApplicationProxy is configured properly for the current context.");
			throw new UserProfileException(StringResourceManager.GetString("SocialTag_Exception_4"));
		}
		termForKeyword = defaultKeywordsTermStore.KeywordsTermSet.CreateTerm(keyword, defaultKeywordsTermStore.DefaultLanguage);
		if (termForKeyword != null)
		{
			defaultKeywordsTermStore.CommitAll();
		}
		return termForKeyword;
	}

	private Term EnsureTermForKeyword(Guid id, string keyword)
	{
		if (id == Guid.Empty)
		{
			throw new ArgumentNullException("id");
		}
		Term termForTermID = GetTermForTermID(id);
		if (termForTermID == null)
		{
			TermStore defaultKeywordsTermStore = TaxonomySession.DefaultKeywordsTermStore;
			if (defaultKeywordsTermStore == null || defaultKeywordsTermStore.KeywordsTermSet == null)
			{
				ULS.SendTraceTag(1718903606u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "SocialTagManager: Current Taxonomy DefaultKeywordsTermStore or KeywordsTermSet unavailable. Ensure the ManagedMetadataServiceApplicationProxy is configured properly for the current context.");
				throw new UserProfileException(StringResourceManager.GetString("SocialTag_Exception_4"));
			}
			termForTermID = GetTermForKeyword(keyword);
			if (termForTermID == null)
			{
				termForTermID = defaultKeywordsTermStore.KeywordsTermSet.CreateTerm(keyword, defaultKeywordsTermStore.DefaultLanguage);
				if (termForTermID != null)
				{
					defaultKeywordsTermStore.CommitAll();
				}
			}
			return termForTermID;
		}
		return termForTermID;
	}

	internal Term GetTermForTermID(Guid termID)
	{
		Term term = TaxonomySession.GetTerm(termID);
		if (term != null && !term.IsAvailableForTagging)
		{
			term = null;
		}
		return term;
	}

	internal Term[] GetTermsForTermIDs(Guid[] termIDs)
	{
		List<Term> list = new List<Term>();
		TermCollection terms = TaxonomySession.GetTerms(termIDs);
		if (terms != null)
		{
			foreach (Term item2 in terms)
			{
				if (item2.IsAvailableForTagging)
				{
					list.Add(item2);
				}
			}
		}
		List<Term> list2 = new List<Term>();
		for (int i = 0; i < termIDs.Length; i = checked(i + 1))
		{
			Term item = null;
			foreach (Term item3 in list)
			{
				if (item3.Id == termIDs[i])
				{
					item = item3;
					break;
				}
			}
			list2.Add(item);
		}
		return list2.ToArray();
	}

	private static string GetParamStringForTerms(Term[] terms)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (Term term in terms)
		{
			if (term != null)
			{
				stringBuilder.Append(term.Id.ToString());
				stringBuilder.Append(' ');
			}
		}
		if (stringBuilder.Length > 0)
		{
			stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
		}
		return stringBuilder.ToString();
	}

	private List<SocialUrl> SecurityTrim(List<SocialUrl> socialUrls)
	{
		if (socialUrls == null)
		{
			throw new ArgumentNullException("socialUrls");
		}
		if (base.IsSocialAdmin)
		{
			return socialUrls;
		}
		List<Uri> target = socialUrls.ConvertAll((SocialUrl item) => item.Url);
		List<Uri> list = Microsoft.Office.Server.SocialData.PluggableSocialSecurityTrimmer.GetTrimmer(base.UserProfileApplicationProxy, base.PartitionID).Trim(target);
		List<SocialUrl> list2 = new List<SocialUrl>();
		foreach (SocialUrl socialUrl in socialUrls)
		{
			if (list.Contains(socialUrl.Url))
			{
				list2.Add(socialUrl);
			}
		}
		return list2;
	}

	internal void MergeTerms(Dictionary<Guid, Guid> mergedTermIDs)
	{
		if (mergedTermIDs == null)
		{
			throw new ArgumentNullException("mergedTermIDs");
		}
		if (mergedTermIDs.Count == 0)
		{
			return;
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<MergedTerms>");
		foreach (Guid key in mergedTermIDs.Keys)
		{
			stringBuilder.Append("<MergedTerm OldID=\"" + key.ToString() + "\" NewID=\"" + mergedTermIDs[key].ToString() + "\"/>");
		}
		stringBuilder.Append("</MergedTerms>");
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_MergeTerms");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@mergedTerms", SqlDbType.Xml).Value = stringBuilder.ToString();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@numDeleted", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@numUpdated", SqlDbType.Int);
		sqlParameter2.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		int num = ((sqlParameter.Value != null && sqlParameter.Value != DBNull.Value) ? ((int)sqlParameter.Value) : 0);
		int num2 = ((sqlParameter2.Value != null && sqlParameter2.Value != DBNull.Value) ? ((int)sqlParameter2.Value) : 0);
		ULS.SendTraceTag(1714975287u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Verbose, "SocialTagManager: Merged {0} Terms for UserProfileAppProxy '{1}': {2} Tags Updated, {3} Tags Deleted as Duplicate After Merge", mergedTermIDs.Count, base.UserProfileApplicationProxy.Name, num2, num);
	}

	internal SocialTag[] GetTags(DateTime startTime, DateTime endTime)
	{
		return GetTags(startTime, endTime, 0, 0);
	}

	internal SocialTag[] GetTags(DateTime startTime, DateTime endTime, int maximumItemsToReturn)
	{
		return GetTags(startTime, endTime, maximumItemsToReturn, 0);
	}

	internal SocialTag[] GetTags(DateTime startTime, DateTime endTime, int maximumItemsToReturn, int startIndex)
	{
		return GetTags(startTime, endTime, includePrivate: false, maximumItemsToReturn, startIndex);
	}

	private SocialTag[] GetTags(DateTime startTime, DateTime endTime, bool includePrivate, int maximumItemsToReturn, int startIndex)
	{
		if (maximumItemsToReturn < 0 || maximumItemsToReturn > 1000)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		List<Guid> list = new List<Guid>();
		List<string> list2 = new List<string>();
		List<DateTime> list3 = new List<DateTime>();
		List<string> list4 = new List<string>();
		List<long> list5 = new List<long>();
		List<Uri> list6 = new List<Uri>();
		List<bool> list7 = new List<bool>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetByTime"))
		{
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = includePrivate;
			if (startIndex > 0)
			{
				sqlCommand.Parameters.Add("@skip", SqlDbType.Int).Value = startIndex;
			}
			if (maximumItemsToReturn > 0)
			{
				sqlCommand.Parameters.Add("@max", SqlDbType.Int).Value = maximumItemsToReturn;
			}
			sqlCommand.CommandType = CommandType.StoredProcedure;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("TermID");
				int ordinal3 = sqlDataReader.GetOrdinal("InputTermLabel");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal5 = sqlDataReader.GetOrdinal("Title");
				int ordinal6 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal7 = sqlDataReader.GetOrdinal("IsPrivate");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetGuid(ordinal2));
					list2.Add(sqlDataReader.IsDBNull(ordinal3) ? null : sqlDataReader.GetString(ordinal3));
					list3.Add(sqlDataReader.GetDateTime(ordinal4));
					list6.Add(new Uri(sqlDataReader.GetString(ordinal)));
					list5.Add(sqlDataReader.GetInt64(ordinal6));
					list4.Add(sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
					list7.Add(sqlDataReader.GetBoolean(ordinal7));
				}
			}
		}
		List<SocialTag> list8 = CreateSocialTags(list, list3, list4, list5, list6, list7, list2);
		return list8.ToArray();
	}

	internal SocialTag AddTag(Uri url, string keyword, string title, bool isPrivate)
	{
		return AddTag(url, EnsureTermForKeyword(keyword), title, isPrivate);
	}

	internal SocialTag AddTag(Uri url, Guid termID, string title, bool isPrivate)
	{
		return AddTag(url, GetTermForTermID(termID), title, isPrivate);
	}

	internal SocialTag AddTag(Uri url, Guid termID, string term, string title, bool isPrivate)
	{
		return AddTag(url, EnsureTermForKeyword(termID, term), title, isPrivate);
	}

	internal SocialTag AddQuickTag(Microsoft.Office.Server.SocialData.QuickTag tag, Uri url, string title, CultureInfo culrure)
	{
		string[] array = new string[1] { "SocialTag_QuickTag_ILikeIt" };
		return AddTag(url, StringResourceManager.GetStringWithCultureInfo(array[(int)tag], culrure), title, isPrivate: false);
	}

	internal void DeleteTag(Uri url, string keyword)
	{
		DeleteTag(url, GetTermForKeyword(keyword));
	}

	internal void DeleteTag(Uri url, Guid termID)
	{
		DeleteTag(url, GetTermForTermID(termID));
	}

	internal Uri[] GetUrls(string keyword)
	{
		return GetUrls(GetTermForKeyword(keyword));
	}

	internal Uri[] GetUrls(Guid termID)
	{
		return GetUrls(GetTermForTermID(termID));
	}

	internal Uri[] GetUrls(string keyword, UserProfile user)
	{
		return GetUrls(GetTermForKeyword(keyword), user);
	}

	internal Uri[] GetUrls(Guid termID, UserProfile user)
	{
		return GetUrls(GetTermForTermID(termID), user);
	}

	internal SocialUrl[] GetAllUrls(string keyword)
	{
		return GetAllUrls(GetTermForKeyword(keyword));
	}

	internal SocialUrl[] GetAllUrls(Guid termID)
	{
		return GetAllUrls(GetTermForTermID(termID));
	}

	internal SocialUrl[] GetAllUrlsTaggedWith(Guid termID, DateTime? from)
	{
		return GetAllUrlsTaggedWith(termID, from, SocialItemPrivacy.IncludeMyPrivateData);
	}

	internal SocialUrl[] GetAllUrlsTaggedWith(Guid termID, DateTime? from, SocialItemPrivacy socialItemPrivacy)
	{
		bool flag = socialItemPrivacy == SocialItemPrivacy.IncludeAllPrivateData;
		bool flag2 = socialItemPrivacy == SocialItemPrivacy.IncludeMyPrivateData;
		if (flag && !base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		Term termForTermID = GetTermForTermID(termID);
		if (termForTermID == null || !termForTermID.IsAvailableForTagging)
		{
			return null;
		}
		List<SocialUrl> list = new List<SocialUrl>();
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetUrlCountsForTerm");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = flag;
		if (flag2)
		{
			sqlCommand.Parameters.Add("@viewer_user_recordID", SqlDbType.BigInt).Value = GetCurrentUserProfileRecordId();
		}
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = termID;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (from.HasValue)
		{
			sqlCommand.Parameters.Add("@from", SqlDbType.DateTime).Value = from;
		}
		using (SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand))
		{
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("Total");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Title");
				while (sqlDataReader.Read())
				{
					Uri deserializedUrl = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal)));
					long count = sqlDataReader.GetInt32(ordinal2);
					DateTime dateTime = sqlDataReader.GetDateTime(ordinal3);
					string title = null;
					if (!sqlDataReader.IsDBNull(ordinal4))
					{
						title = sqlDataReader.GetString(ordinal4);
					}
					list.Add(new SocialUrl(deserializedUrl, count, title, dateTime));
				}
				list = SecurityTrim(list);
			}
		}
		return list.ToArray();
	}

	internal UserProfile[] GetAllUsers(Guid termID, Uri url)
	{
		return GetAllUsers(termID, url, 0);
	}

	internal UserProfile[] GetAllUsers(Guid termID, Uri url, int maximumItemsToReturn)
	{
		return GetAllUsers(termID, url, maximumItemsToReturn, SocialItemPrivacy.IncludeMyPrivateData);
	}

	internal UserProfile[] GetAllUsers(Guid termID, Uri url, int maximumItemsToReturn, SocialItemPrivacy socialItemPrivacy)
	{
		if (null != url)
		{
			url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		}
		if (maximumItemsToReturn < 0)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		bool flag = socialItemPrivacy == SocialItemPrivacy.IncludeAllPrivateData;
		bool flag2 = socialItemPrivacy == SocialItemPrivacy.IncludeMyPrivateData;
		if (flag && !base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetUsersForTerm");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = flag;
		if (flag2)
		{
			sqlCommand.Parameters.Add("@viewer_user_recordID", SqlDbType.BigInt).Value = GetCurrentUserProfileRecordId();
		}
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = termID;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (null != url)
		{
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		}
		if (maximumItemsToReturn > 0)
		{
			sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn;
		}
		List<long> list = new List<long>();
		using (SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand))
		{
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
				while (sqlDataReader.Read())
				{
					long @int = sqlDataReader.GetInt64(ordinal);
					list.Add(@int);
				}
			}
		}
		if (list != null && list.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list, includeNullsForUnresolvableUsers: false);
			return bulkUserProfiles.ToArray();
		}
		return new UserProfile[0];
	}

	internal SocialTag[] GetTags(Uri url, UserProfile owner, DateTime? fromDate, DateTime? toDate)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<Guid> list = new List<Guid>();
		List<DateTime> list2 = new List<DateTime>();
		List<string> list3 = new List<string>();
		List<long> list4 = new List<long>();
		List<Uri> list5 = new List<Uri>();
		List<bool> list6 = new List<bool>();
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForUrlByTime"))
		{
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.OriginalString;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			if (owner != null)
			{
				sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = owner.RecordId;
			}
			if (fromDate.HasValue)
			{
				sqlCommand.Parameters.Add("@fromDate", SqlDbType.DateTime).Value = fromDate.Value;
			}
			if (toDate.HasValue)
			{
				sqlCommand.Parameters.Add("@toDate", SqlDbType.DateTime).Value = toDate.Value;
			}
			sqlCommand.CommandType = CommandType.StoredProcedure;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("TermID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Title");
				int ordinal5 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal6 = sqlDataReader.GetOrdinal("IsPrivate");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetGuid(ordinal2));
					list2.Add(sqlDataReader.GetDateTime(ordinal3));
					list5.Add(new Uri(sqlDataReader.GetString(ordinal)));
					list4.Add(sqlDataReader.GetInt64(ordinal5));
					list3.Add(sqlDataReader.IsDBNull(ordinal4) ? null : sqlDataReader.GetString(ordinal4));
					list6.Add(sqlDataReader.GetBoolean(ordinal6));
				}
			}
		}
		List<SocialTag> list7 = CreateSocialTags(list, list2, list3, list4, list5, list6, null);
		return list7.ToArray();
	}

	internal SocialTag[] GetTags(Uri url, int maximumItemsToReturn)
	{
		return GetTags(url, maximumItemsToReturn, SocialItemPrivacy.IncludeMyPrivateData);
	}

	internal SocialTag[] GetTags(Uri url, int maximumItemsToReturn, SocialItemPrivacy socialItemPrivacy)
	{
		if (url == null)
		{
			throw new ArgumentOutOfRangeException("url");
		}
		if (maximumItemsToReturn < 0 || maximumItemsToReturn > 1000)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		bool flag = socialItemPrivacy == SocialItemPrivacy.IncludeAllPrivateData;
		bool flag2 = socialItemPrivacy == SocialItemPrivacy.IncludeMyPrivateData;
		if (flag && !base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<Guid> list = new List<Guid>();
		List<DateTime> list2 = new List<DateTime>();
		List<string> list3 = new List<string>();
		List<long> list4 = new List<long>();
		List<Uri> list5 = new List<Uri>();
		List<bool> list6 = new List<bool>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForUrl"))
		{
			sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = flag;
			if (flag2)
			{
				sqlCommand.Parameters.Add("@viewer_user_recordID", SqlDbType.BigInt).Value = GetCurrentUserProfileRecordId();
			}
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			if (maximumItemsToReturn > 0)
			{
				sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn;
			}
			sqlCommand.CommandType = CommandType.StoredProcedure;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("TermID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Title");
				int ordinal5 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal6 = sqlDataReader.GetOrdinal("IsPrivate");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetGuid(ordinal2));
					list2.Add(sqlDataReader.GetDateTime(ordinal3));
					list5.Add(new Uri(sqlDataReader.GetString(ordinal)));
					list4.Add(sqlDataReader.GetInt64(ordinal5));
					list3.Add(sqlDataReader.IsDBNull(ordinal4) ? null : sqlDataReader.GetString(ordinal4));
					list6.Add(sqlDataReader.GetBoolean(ordinal6));
				}
			}
		}
		List<SocialTag> list7 = CreateSocialTags(list, list2, list3, list4, list5, list6, null);
		return list7.ToArray();
	}

	internal SocialTag[] GetTagsForReplication(UserProfile owner)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (owner == null)
		{
			throw new ArgumentNullException("owner");
		}
		List<Guid> list = new List<Guid>();
		List<string> list2 = new List<string>();
		List<DateTime> list3 = new List<DateTime>();
		List<string> list4 = new List<string>();
		List<long> list5 = new List<long>();
		List<Uri> list6 = new List<Uri>();
		List<bool> list7 = new List<bool>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForReplicationByUser"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = owner.RecordId;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("TermID");
				int ordinal3 = sqlDataReader.GetOrdinal("InputTermLabel");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal5 = sqlDataReader.GetOrdinal("Title");
				int ordinal6 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal7 = sqlDataReader.GetOrdinal("IsPrivate");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetGuid(ordinal2));
					list2.Add(sqlDataReader.IsDBNull(ordinal3) ? null : sqlDataReader.GetString(ordinal3));
					list3.Add(sqlDataReader.GetDateTime(ordinal4));
					list6.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal))));
					list5.Add(sqlDataReader.GetInt64(ordinal6));
					list4.Add(sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
					list7.Add(sqlDataReader.GetBoolean(ordinal7));
				}
			}
		}
		List<SocialTag> list8 = CreateSocialTags(list, list3, list4, list5, list6, list7, list2);
		return list8.ToArray();
	}

	internal SocialTag[] GetTagsForReplication(DateTime startTime, DateTime endTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<Guid> list = new List<Guid>();
		List<string> list2 = new List<string>();
		List<DateTime> list3 = new List<DateTime>();
		List<string> list4 = new List<string>();
		List<long> list5 = new List<long>();
		List<Uri> list6 = new List<Uri>();
		List<bool> list7 = new List<bool>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForReplicationByTime"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("TermID");
				int ordinal3 = sqlDataReader.GetOrdinal("InputTermLabel");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal5 = sqlDataReader.GetOrdinal("Title");
				int ordinal6 = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal7 = sqlDataReader.GetOrdinal("IsPrivate");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetGuid(ordinal2));
					list2.Add(sqlDataReader.IsDBNull(ordinal3) ? null : sqlDataReader.GetString(ordinal3));
					list3.Add(sqlDataReader.GetDateTime(ordinal4));
					list6.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal))));
					list5.Add(sqlDataReader.GetInt64(ordinal6));
					list4.Add(sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
					list7.Add(sqlDataReader.GetBoolean(ordinal7));
				}
			}
		}
		List<SocialTag> list8 = CreateSocialTags(list, list3, list4, list5, list6, list7, list2);
		return list8.ToArray();
	}

	internal DeletedSocialTag[] GetDeletedTags(DateTime startTime, DateTime endTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<long> list = new List<long>();
		List<Uri> list2 = new List<Uri>();
		List<DateTime> list3 = new List<DateTime>();
		List<Guid> list4 = new List<Guid>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetDeletes"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@startTime", SqlDbType.DateTime).Value = startTime;
			sqlCommand.Parameters.Add("@endTime", SqlDbType.DateTime).Value = endTime;
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal2 = sqlDataReader.GetOrdinal("Url");
				int ordinal3 = sqlDataReader.GetOrdinal("DeletedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("TermID");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetInt64(ordinal));
					list2.Add(Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal2))));
					list3.Add(sqlDataReader.GetDateTime(ordinal3));
					list4.Add(sqlDataReader.GetGuid(ordinal4));
				}
			}
		}
		List<DeletedSocialTag> list5 = new List<DeletedSocialTag>();
		if (list.Count > 0)
		{
			List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(list);
			for (int i = 0; i < bulkUserProfiles.Count; i = checked(i + 1))
			{
				if (bulkUserProfiles[i] == null)
				{
					ULS.SendTraceTag(1714973239u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", list[i]);
				}
				else
				{
					list5.Add(new DeletedSocialTag(bulkUserProfiles[i], list2[i], list3[i], list4[i]));
				}
			}
		}
		return list5.ToArray();
	}

	internal void ReplicateLiveTag(SocialTag liveTag)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (liveTag == null)
		{
			throw new ArgumentNullException("liveTag");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_ReplicateForLive");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = liveTag.Owner.RecordId;
		sqlCommand.Parameters.Add("@userID", SqlDbType.UniqueIdentifier).Value = liveTag.Owner.ID;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = liveTag.Url.AbsoluteUri;
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = liveTag.TermID;
		sqlCommand.Parameters.Add("@inputTermLabel", SqlDbType.NVarChar, 255).Value = liveTag.InputTermLabel;
		sqlCommand.Parameters.Add("@isPrivate", SqlDbType.Bit).Value = liveTag.IsPrivate;
		sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar, 500).Value = liveTag.Title;
		sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime).Value = liveTag.LastModifiedTime;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void ReplicateDeletedTag(DeletedSocialTag deletedTag)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (deletedTag == null)
		{
			throw new ArgumentNullException("deletedTag");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_ReplicateForDelete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = deletedTag.Owner.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = deletedTag.Url.AbsoluteUri;
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = deletedTag.TermID;
		sqlCommand.Parameters.Add("@deletedTime", SqlDbType.DateTime).Value = deletedTag.DeletedTime;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	private List<SocialTag> CreateSocialTags(List<Guid> termIDs, List<DateTime> lmts, List<string> titles, List<long> rgUserRecordIds, List<Uri> urls, List<bool> isPrivates, List<string> inputTermLabels)
	{
		List<SocialTag> list = new List<SocialTag>();
		bool flag = UseLazyTermBinding && inputTermLabels != null;
		if (termIDs == null || termIDs.Count == 0)
		{
			return list;
		}
		if (termIDs.Count != lmts.Count || termIDs.Count != titles.Count || termIDs.Count != rgUserRecordIds.Count || termIDs.Count != urls.Count || termIDs.Count != isPrivates.Count || (flag && termIDs.Count != inputTermLabels.Count))
		{
			ULS.SendTraceTag(1681221223u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Count of data passed to do not match");
			throw new ArgumentException(StringResourceManager.GetString("SocialTag_Exception_2"));
		}
		Term[] array = null;
		if (!flag)
		{
			array = GetTermsForTermIDs(termIDs.ToArray());
		}
		List<UserProfile> bulkUserProfiles = GetBulkUserProfiles(rgUserRecordIds);
		for (int i = 0; i < termIDs.Count; i = checked(i + 1))
		{
			Term term = null;
			if (!flag)
			{
				term = array[i];
			}
			else if (inputTermLabels[i] == null)
			{
				term = GetTermForTermID(termIDs[i]);
			}
			if (term == null && (!flag || inputTermLabels[i] == null))
			{
				ULS.SendTraceTag(1701851696u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Term not available for TermID: {0}", termIDs[i]);
				continue;
			}
			if (bulkUserProfiles[i] == null)
			{
				ULS.SendTraceTag(1681221225u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "UserProfile not found for Recordid: {0}", rgUserRecordIds[i]);
				continue;
			}
			Uri deserializedUrl = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(urls[i]);
			if (term != null)
			{
				list.Add(new SocialTag(this, bulkUserProfiles[i], deserializedUrl, lmts[i], term, titles[i], isPrivates[i]));
			}
			else
			{
				list.Add(new SocialTag(this, bulkUserProfiles[i], deserializedUrl, lmts[i], termIDs[i], inputTermLabels[i], titles[i], isPrivates[i]));
			}
		}
		return list;
	}

	internal DateTime RefreshTagClouds(DateTime lastRunTime)
	{
		if (!base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_RefreshTagClouds");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@lastRunTime", SqlDbType.DateTime).Value = lastRunTime;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@currentRefreshTime", SqlDbType.DateTime);
		sqlParameter.Direction = ParameterDirection.Output;
		sqlCommand.CommandTimeout = 1200;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		DateTime result = (DateTime)SqlDateTime.MinValue;
		if (sqlParameter.Value != DBNull.Value && sqlParameter.Value != null)
		{
			result = (DateTime)sqlParameter.Value;
		}
		return result;
	}

	internal SocialTag[] GetTags(Term[] terms, int maximumItemsToReturn, SocialItemPrivacy socialItemPrivacy)
	{
		if (terms == null)
		{
			throw new ArgumentNullException("terms");
		}
		if (maximumItemsToReturn < 0)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		bool flag = socialItemPrivacy == SocialItemPrivacy.IncludeAllPrivateData;
		bool flag2 = socialItemPrivacy == SocialItemPrivacy.IncludeMyPrivateData;
		if (flag && !base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		List<long> list = new List<long>();
		List<Uri> list2 = new List<Uri>();
		List<Guid> list3 = new List<Guid>();
		List<DateTime> list4 = new List<DateTime>();
		List<string> list5 = new List<string>();
		List<bool> list6 = new List<bool>();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForTerms"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = flag;
			if (flag2)
			{
				sqlCommand.Parameters.Add("@viewer_user_recordID", SqlDbType.BigInt).Value = GetCurrentUserProfileRecordId();
			}
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@termIDs", SqlDbType.VarChar).Value = GetParamStringForTerms(terms);
			if (maximumItemsToReturn > 0)
			{
				sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn;
			}
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
				int ordinal2 = sqlDataReader.GetOrdinal("Url");
				int ordinal3 = sqlDataReader.GetOrdinal("TermID");
				int ordinal4 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal5 = sqlDataReader.GetOrdinal("Title");
				int ordinal6 = sqlDataReader.GetOrdinal("IsPrivate");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetInt64(ordinal));
					list2.Add(new Uri(sqlDataReader.GetString(ordinal2)));
					list3.Add(sqlDataReader.GetGuid(ordinal3));
					list4.Add(sqlDataReader.GetDateTime(ordinal4));
					list6.Add(sqlDataReader.GetBoolean(ordinal6));
					list5.Add(sqlDataReader.IsDBNull(ordinal5) ? null : sqlDataReader.GetString(ordinal5));
				}
			}
		}
		List<SocialTag> data = CreateSocialTags(list3, list4, list5, list, list2, list6, null);
		data = SecurityTrim(data);
		return data.ToArray();
	}

	internal void ExportTags(Stream stream)
	{
		if (stream == null)
		{
			return;
		}
		checked
		{
			using StreamWriter streamWriter = new StreamWriter(stream, Encoding.UTF8);
			DateTime value = SqlDateTime.MinValue.Value;
			DateTime value2 = SqlDateTime.MaxValue.Value;
			bool includePrivate = true;
			int num = 1000;
			int num2 = 0;
			SocialTag[] array = null;
			int num3 = 0;
			bool flag = true;
			do
			{
				array = GetTags(value, value2, includePrivate, num, num2);
				SocialTag[] array2 = array;
				foreach (SocialTag socialTag in array2)
				{
					streamWriter.WriteLine(string.Format("{0}; {1}; {2}; {3}; {4}; {5}", socialTag.Owner.AccountName, socialTag.LastModifiedTime, socialTag.Url.ToString(), socialTag.IsPrivate ? "Private" : "Public", socialTag.InputTermLabel, socialTag.Title));
				}
				num3 += array.Length;
				if (array.Length == num)
				{
					num2 += num;
				}
				else
				{
					flag = false;
				}
			}
			while (flag);
			SPUserEngagement.WriteLog("TagsAndNotesExportTags", new Dictionary<string, object> { { "TagsCount", num3 } });
			ULS.SendTraceTag(6354387u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Export {0} tags on the tenant {1}.", num3, base.PartitionID.ToString());
		}
	}

	/// <summary>Creates a <see cref="T:Microsoft.Office.Server.SocialData.SocialTag" /> object with the specified <see cref="T:System.Uri" /> and <see cref="T:Microsoft.SharePoint.Taxonomy.Term" />. </summary>
	/// <param name="url"></param>
	/// <param name="term">A <see cref="T:Microsoft.SharePoint.Taxonomy.Term" /> object. The term must exist in the taxonomy that you are using.</param>
	[Obsolete("This method is deprecated")]
	public SocialTag AddTag(Uri url, Term term)
	{
		return AddTag(url, term, null);
	}

	/// <summary>Creates a <see cref="T:Microsoft.Office.Server.SocialData.SocialTag" /> object with the specified <see cref="T:System.Uri" />, <see cref="T:Microsoft.SharePoint.Taxonomy.Term" />, and <see cref="T:System.String" />. </summary>
	/// <param name="url"></param>
	/// <param name="term">A <see cref="T:Microsoft.SharePoint.Taxonomy.Term" /> object. The term must exist in the taxonomy that you are using.</param>
	/// <param name="title">The title of the Web page whose URL is being tagged.</param>
	[Obsolete("This method is deprecated")]
	public SocialTag AddTag(Uri url, Term term, string title)
	{
		return AddTag(url, term, title, isPrivate: false);
	}

	/// <summary>Creates a <see cref="T:Microsoft.Office.Server.SocialData.SocialTag" /> with the specified <see cref="T:System.Uri" />, <see cref="T:Microsoft.SharePoint.Taxonomy.Term" />, <see cref="T:System.String" /> and <see cref="T:System.Boolean" />.</summary>
	/// <param name="url"></param>
	/// <param name="term">A <see cref="T:Microsoft.SharePoint.Taxonomy.Term" /> object. The term must exist in the taxonomy that you are using.</param>
	/// <param name="title">The title of the Web page whose URL is being tagged.</param>
	/// <param name="isPrivate">A Boolean value indicating whether the social tag is private. If it is not private, the tag will be visible to users other than the owner.</param>
	[Obsolete("This method is deprecated")]
	public SocialTag AddTag(Uri url, Term term, string title, bool isPrivate)
	{
		return AddTag(url, term, title, isPrivate, GetCurrentUserProfile());
	}

	internal SocialTag AddTag(Uri url, Term term, string title, UserProfile owner)
	{
		return AddTag(url, term, title, isPrivate: false, owner);
	}

	private SocialTag AddTag(Uri url, Term term, string title, bool isPrivate, UserProfile user)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		if (term == null)
		{
			throw new ArgumentNullException("term");
		}
		if (!term.IsAvailableForTagging)
		{
			throw new InvalidOperationException();
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		if (user == null)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_Add");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		sqlCommand.Parameters.Add("@userID", SqlDbType.UniqueIdentifier).Value = user.ID;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = term.Id;
		sqlCommand.Parameters.Add("@inputTermLabel", SqlDbType.NVarChar, 255).Value = term.Name;
		sqlCommand.Parameters.Add("@isPrivate", SqlDbType.Bit).Value = isPrivate;
		if (!string.IsNullOrEmpty(title))
		{
			sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar, 500).Value = title;
		}
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
		sqlParameter.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		DateTime lastModifiedTime = DateTime.MinValue;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			lastModifiedTime = (DateTime)sqlParameter.Value;
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(url);
		return new SocialTag(this, user, url, lastModifiedTime, term, title, isPrivate);
	}

	/// <summary>Deletes a social tag for the specified <see cref="T:System.Uri" /> and <see cref="T:Microsoft.SharePoint.Taxonomy.Term" />.</summary>
	/// <param name="url"></param>
	/// <param name="term"></param>
	[Obsolete("this method is deprecated")]
	public void DeleteTag(Uri url, Term term)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		if (term == null)
		{
			throw new ArgumentNullException("term");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_Delete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = term.Id;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal void DeleteTag(UserProfile owner, Uri url, Term term)
	{
		if (term == null)
		{
			throw new ArgumentNullException("term");
		}
		DeleteTag(owner, url, term.Id, isImpersonatingOwner: true);
	}

	internal void DeleteTag(UserProfile owner, Uri url, Guid termId)
	{
		DeleteTag(owner, url, termId, isImpersonatingOwner: false);
	}

	private void DeleteTag(UserProfile owner, Uri url, Guid termId, bool isImpersonatingOwner)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		if (!base.IsSocialAdmin && !owner.IsSelf && !isImpersonatingOwner)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_Delete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = owner.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = termId;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	/// <summary>Deletes all social tags.</summary>
	[Obsolete("this method is deprecated")]
	public void DeleteTags()
	{
		DeleteTags(null);
	}

	/// <summary>Deletes all social tags on a specified URL.</summary>
	/// <param name="url"></param>
	[Obsolete("this method is deprecated")]
	public void DeleteTags(Uri url)
	{
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		if (null != url)
		{
			url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_Delete");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		if (null != url)
		{
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		}
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
	}

	/// <summary>Retrieves an array of all SocialTerm objects owned by the current user.</summary>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetTerms()
	{
		return GetTerms(0);
	}

	/// <summary>Retrieves an array of SocialTerm objects owned by the current user.</summary>
	/// <param name="maximumItemsToReturn">The maximum size of the array.</param>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetTerms(int maximumItemsToReturn)
	{
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		return GetTerms(currentUserProfile, maximumItemsToReturn);
	}

	/// <summary>Retrieves an array of all SocialTerm objects owned by the specified user.</summary>
	/// <param name="user"></param>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetTerms(UserProfile user)
	{
		return GetTerms(user, 0);
	}

	/// <summary>Retrieves an array of SocialTerm objects owned by the specified user.</summary>
	/// <param name="user"></param>
	/// <param name="maximumItemsToReturn">The maximum size of the array.</param>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetTerms(UserProfile user, int maximumItemsToReturn)
	{
		return GetTerms(user, maximumItemsToReturn, SocialItemPrivacy.IncludeMyPrivateData);
	}

	[Obsolete("this method is obsolete")]
	public SocialTerm[] GetTerms(UserProfile user, int maximumItemsToReturn, SocialItemPrivacy socialItemPrivacy)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		if (maximumItemsToReturn < 0 || maximumItemsToReturn > 3000)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		bool flag = socialItemPrivacy == SocialItemPrivacy.IncludeAllPrivateData;
		bool flag2 = socialItemPrivacy == SocialItemPrivacy.IncludeMyPrivateData;
		if (flag && !base.IsSocialAdmin && !user.IsSelf)
		{
			throw new UnauthorizedAccessException();
		}
		bool flag3 = flag || (flag2 && user.IsSelf);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetTermsForUser");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		if (maximumItemsToReturn > 0)
		{
			sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn;
		}
		sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = flag3;
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<Guid> list = new List<Guid>();
		List<int> list2 = new List<int>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("TermID");
			int ordinal2 = sqlDataReader.GetOrdinal("TermCount");
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(ordinal));
				list2.Add(sqlDataReader.GetInt32(ordinal2));
			}
		}
		Term[] termsForTermIDs = GetTermsForTermIDs(list.ToArray());
		List<SocialTerm> list3 = new List<SocialTerm>();
		for (int i = 0; i < termsForTermIDs.Length; i = checked(i + 1))
		{
			if (termsForTermIDs[i] != null && termsForTermIDs[i].IsAvailableForTagging)
			{
				list3.Add(new SocialTerm(termsForTermIDs[i], list2[i]));
			}
		}
		return list3.ToArray();
	}

	/// <summary>Retrieves an array of all SocialTerm objects that have been associated with the specified URL by a SocialTag.</summary>
	/// <param name="url"></param>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetTerms(Uri url)
	{
		return GetTerms(url, 0);
	}

	/// <summary>Retrieves an array of SocialTerm objects that have been associated with the specified URL by a SocialTag.</summary>
	/// <param name="url"></param>
	/// <param name="maximumItemsToReturn">The maximum size of the array.</param>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetTerms(Uri url, int maximumItemsToReturn)
	{
		return GetTerms(url, maximumItemsToReturn, SocialItemPrivacy.IncludeMyPrivateData);
	}

	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetTerms(Uri url, int maximumItemsToReturn, SocialItemPrivacy socialItemPrivacy)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		if (maximumItemsToReturn < 0 || maximumItemsToReturn > 1000)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		bool flag = socialItemPrivacy == SocialItemPrivacy.IncludeAllPrivateData;
		bool flag2 = socialItemPrivacy == SocialItemPrivacy.IncludeMyPrivateData;
		if (flag && !base.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetTermsForUrl");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = flag;
		if (flag2)
		{
			sqlCommand.Parameters.Add("@viewer_user_recordID", SqlDbType.BigInt).Value = GetCurrentUserProfileRecordId();
		}
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		if (maximumItemsToReturn > 0)
		{
			sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn;
		}
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<Guid> list = new List<Guid>();
		List<int> list2 = new List<int>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("TermID");
			int ordinal2 = sqlDataReader.GetOrdinal("TermCount");
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(ordinal));
				list2.Add(sqlDataReader.GetInt32(ordinal2));
			}
		}
		Term[] termsForTermIDs = GetTermsForTermIDs(list.ToArray());
		List<SocialTerm> list3 = new List<SocialTerm>();
		for (int i = 0; i < termsForTermIDs.Length; i = checked(i + 1))
		{
			if (termsForTermIDs[i] != null && termsForTermIDs[i].IsAvailableForTagging)
			{
				list3.Add(new SocialTerm(termsForTermIDs[i], list2[i]));
			}
		}
		return list3.ToArray();
	}

	/// <summary>Retrieves an array of all SocialTerm objects in the term store.</summary>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetAllTerms()
	{
		return GetAllTerms(0);
	}

	/// <summary>Retrieves an array of SocialTerm objects in the term store.</summary>
	/// <param name="maximumItemsToReturn">The maximum size of the array.</param>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetAllTerms(int maximumItemsToReturn)
	{
		if (maximumItemsToReturn < 0)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetTerms");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (maximumItemsToReturn > 0)
		{
			sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn;
		}
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<Guid> list = new List<Guid>();
		List<long> list2 = new List<long>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("TermID");
			int ordinal2 = sqlDataReader.GetOrdinal("TermCount");
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(ordinal));
				list2.Add(sqlDataReader.GetInt64(ordinal2));
			}
		}
		Term[] termsForTermIDs = GetTermsForTermIDs(list.ToArray());
		List<SocialTerm> list3 = new List<SocialTerm>();
		for (int i = 0; i < termsForTermIDs.Length; i = checked(i + 1))
		{
			if (termsForTermIDs[i] != null && termsForTermIDs[i].IsAvailableForTagging)
			{
				list3.Add(new SocialTerm(termsForTermIDs[i], list2[i]));
			}
		}
		return list3.ToArray();
	}

	/// <summary>Retrieves an array of SocialTerm objects in the term store.</summary>
	/// <param name="urlFolder">A URL representing the location in the term store from which to retrieve the social terms.</param>
	/// <param name="maximumItemsToReturn">The maximum size of the array.</param>
	[Obsolete("this method is deprecated")]
	public SocialTerm[] GetAllTerms(Uri urlFolder, int maximumItemsToReturn)
	{
		if (null == urlFolder)
		{
			throw new ArgumentNullException("urlFolder");
		}
		if (maximumItemsToReturn < 0 || maximumItemsToReturn > 1000)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		urlFolder = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(urlFolder);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetTermsForUrlBase");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = urlFolder.AbsoluteUri;
		if (maximumItemsToReturn > 0)
		{
			sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn;
		}
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<Guid> list = new List<Guid>();
		List<long> list2 = new List<long>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("TermID");
			int ordinal2 = sqlDataReader.GetOrdinal("TermCount");
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(ordinal));
				list2.Add(sqlDataReader.GetInt64(ordinal2));
			}
		}
		Term[] termsForTermIDs = GetTermsForTermIDs(list.ToArray());
		List<SocialTerm> list3 = new List<SocialTerm>();
		for (int i = 0; i < termsForTermIDs.Length; i = checked(i + 1))
		{
			if (termsForTermIDs[i] != null)
			{
				list3.Add(new SocialTerm(termsForTermIDs[i], list2[i]));
			}
		}
		return list3.ToArray();
	}

	/// <summary>Gets a count of all SocialTag objects owned by the specified user.</summary>
	/// <param name="user"></param>
	[Obsolete("this method is deprecated")]
	public int GetCount(UserProfile user)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		return GetCountInternal(user, null);
	}

	internal int GetCountInternal(UserProfile user, Uri url)
	{
		if (null != url)
		{
			url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_Count");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		if (user != null)
		{
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
			sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = VerifyAccessRightToPrivateItem(user);
		}
		else
		{
			sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = false;
		}
		if (null != url)
		{
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		}
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@count", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		int result = 0;
		if (sqlParameter.Value != null && sqlParameter.Value != DBNull.Value)
		{
			result = (int)sqlParameter.Value;
		}
		return result;
	}

	/// <summary>Retrieves an array of SocialTag objects owned by the specified user.</summary>
	/// <param name="user"></param>
	[Obsolete("this method is deprecated")]
	public SocialTag[] GetTags(UserProfile user)
	{
		return GetTags(user, 0, 0);
	}

	/// <summary>Retrieves an array of SocialTag objects owned by the specified user.</summary>
	/// <param name="user"></param>
	/// <param name="maximumItemsToReturn">The maximum size of the array.</param>
	[Obsolete("this method is deprecated")]
	public SocialTag[] GetTags(UserProfile user, int maximumItemsToReturn)
	{
		return GetTags(user, maximumItemsToReturn, 0);
	}

	/// <summary>Retrieves an array of SocialTag objects owned by the specified user.</summary>
	/// <param name="user"></param>
	/// <param name="maximumItemsToReturn">The maximum size of the array.</param>
	/// <param name="startIndex">The index of the first SocialTag to be retrieved from the database.</param>
	[Obsolete("this method is deprecated")]
	public SocialTag[] GetTags(UserProfile user, int maximumItemsToReturn, int startIndex)
	{
		return GetTags(user, maximumItemsToReturn, startIndex, user?.IsSelf ?? false, null, null);
	}

	internal SocialTag[] GetTags(UserProfile user, int maximumItemsToReturn, int startIndex, bool includePrivate, DateTime? fromDate, DateTime? toDate)
	{
		return GetTags(user, maximumItemsToReturn, startIndex, includePrivate, fromDate, toDate, null);
	}

	internal SocialTag[] GetTags(UserProfile user, int maximumItemsToReturn, int startIndex, bool includePrivate, DateTime? fromDate, DateTime? toDate, Guid? termID)
	{
		if (user == null)
		{
			throw new UnauthorizedAccessException();
		}
		if (maximumItemsToReturn < 0)
		{
			throw new ArgumentOutOfRangeException("maximumItemsToReturn");
		}
		if (startIndex < 0)
		{
			throw new ArgumentOutOfRangeException("startIndex");
		}
		if (includePrivate && !VerifyAccessRightToPrivateItem(user))
		{
			throw new UnauthorizedAccessException();
		}
		checked
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForUser");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
			sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = includePrivate;
			if (maximumItemsToReturn > 0)
			{
				sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = maximumItemsToReturn + startIndex;
			}
			if (fromDate.HasValue)
			{
				sqlCommand.Parameters.Add("@fromDate", SqlDbType.DateTime).Value = fromDate.Value;
			}
			if (toDate.HasValue)
			{
				sqlCommand.Parameters.Add("@toDate", SqlDbType.DateTime).Value = toDate.Value;
			}
			if (termID.HasValue)
			{
				sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = termID.Value;
			}
			using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
			SocialDataManager.SkipRows(sqlDataReader, startIndex);
			List<Guid> list = new List<Guid>();
			List<DateTime> list2 = new List<DateTime>();
			List<string> list3 = new List<string>();
			List<Uri> list4 = new List<Uri>();
			List<bool> list5 = new List<bool>();
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("Url");
				int ordinal2 = sqlDataReader.GetOrdinal("TermID");
				int ordinal3 = sqlDataReader.GetOrdinal("LastModifiedTime");
				int ordinal4 = sqlDataReader.GetOrdinal("Title");
				int ordinal5 = sqlDataReader.GetOrdinal("IsPrivate");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetGuid(ordinal2));
					list2.Add(sqlDataReader.GetDateTime(ordinal3));
					list4.Add(new Uri(sqlDataReader.GetString(ordinal)));
					list3.Add(sqlDataReader.IsDBNull(ordinal4) ? null : sqlDataReader.GetString(ordinal4));
					list5.Add(sqlDataReader.GetBoolean(ordinal5));
				}
			}
			Term[] termsForTermIDs = GetTermsForTermIDs(list.ToArray());
			List<SocialTag> list6 = new List<SocialTag>();
			for (int i = 0; i < termsForTermIDs.Length; i++)
			{
				if (termsForTermIDs[i] != null && termsForTermIDs[i].IsAvailableForTagging)
				{
					Uri deserializedUrl = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(list4[i]);
					list6.Add(new SocialTag(this, user, deserializedUrl, list2[i], termsForTermIDs[i], list3[i], list5[i]));
				}
			}
			if (!user.IsSelf)
			{
				list6 = SecurityTrim(list6);
			}
			return list6.ToArray();
		}
	}

	/// <summary>Retrieves an array of SocialTag objects that are owned by the current user and that contain the specified URL.</summary>
	/// <param name="url">A <see cref="T:System.Uri" /> object.</param>
	[Obsolete("this method is obsolete")]
	public SocialTag[] GetTags(Uri url)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetForUrlByUser");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		sqlCommand.Parameters.Add("@includePrivate", SqlDbType.Bit).Value = true;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<Guid> list = new List<Guid>();
		List<DateTime> list2 = new List<DateTime>();
		List<string> list3 = new List<string>();
		List<bool> list4 = new List<bool>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("TermID");
			int ordinal2 = sqlDataReader.GetOrdinal("LastModifiedTime");
			int ordinal3 = sqlDataReader.GetOrdinal("Title");
			int ordinal4 = sqlDataReader.GetOrdinal("IsPrivate");
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(ordinal));
				list2.Add(sqlDataReader.GetDateTime(ordinal2));
				list3.Add(sqlDataReader.IsDBNull(ordinal3) ? null : sqlDataReader.GetString(ordinal3));
				list4.Add(sqlDataReader.GetBoolean(ordinal4));
			}
		}
		Term[] termsForTermIDs = GetTermsForTermIDs(list.ToArray());
		List<SocialTag> list5 = new List<SocialTag>();
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(url);
		for (int i = 0; i < termsForTermIDs.Length; i = checked(i + 1))
		{
			if (termsForTermIDs[i] != null && termsForTermIDs[i].IsAvailableForTagging)
			{
				list5.Add(new SocialTag(this, currentUserProfile, url, list2[i], termsForTermIDs[i], list3[i], list4[i]));
			}
		}
		list5 = SecurityTrim(list5);
		return list5.ToArray();
	}

	/// <summary>Retrieves an array of all URLs that are associated with a specified taxonomy term by a SocialTag object.</summary>
	/// <param name="term"></param>
	[Obsolete("this method is obsolete")]
	public Uri[] GetUrls(Term term)
	{
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		return GetUrls(term, currentUserProfile);
	}

	/// <summary>Retrieves an array of all URLs that are owned by the specified user and associated with a specified taxonomy term by a SocialTag object.</summary>
	/// <param name="term"></param>
	/// <param name="user">A <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object.</param>
	[Obsolete("this method is obsolete")]
	public Uri[] GetUrls(Term term, UserProfile user)
	{
		if (term == null)
		{
			throw new ArgumentNullException("term");
		}
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_GetUrlsForTerm");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = term.Id;
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = user.RecordId;
		using SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand);
		List<Uri> list = new List<Uri>();
		if (sqlDataReader.HasRows)
		{
			int ordinal = sqlDataReader.GetOrdinal("Url");
			while (sqlDataReader.Read())
			{
				Uri deserializedUrl = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetDeserializedUrl(new Uri(sqlDataReader.GetString(ordinal)));
				list.Add(deserializedUrl);
			}
		}
		return list.ToArray();
	}

	/// <summary>Retrieves an array of SocialUrl objects that have been tagged with the specified term.</summary>
	/// <param name="term"></param>
	[Obsolete("this method is obsolete")]
	public SocialUrl[] GetAllUrls(Term term)
	{
		return GetAllUrlsTaggedWith(term.Id, null);
	}

	internal DateTime UpdateTag(Uri url, Guid termID, string title, bool isPrivate)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		url = Microsoft.Office.Server.SocialData.AlternateAccessMapping.GetSerializedUrl(url);
		UserProfile currentUserProfile = GetCurrentUserProfile();
		if (currentUserProfile == null)
		{
			throw new UnauthorizedAccessException();
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_SocialTags_Update");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@user_recordID", SqlDbType.BigInt).Value = currentUserProfile.RecordId;
		sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar, 2084).Value = url.AbsoluteUri;
		sqlCommand.Parameters.Add("@termID", SqlDbType.UniqueIdentifier).Value = termID;
		sqlCommand.Parameters.Add("@isPrivate", SqlDbType.Bit).Value = isPrivate;
		if (!string.IsNullOrEmpty(title))
		{
			sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar, 500).Value = title;
		}
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastModifiedTime", SqlDbType.DateTime);
		sqlParameter.Direction = ParameterDirection.Output;
		base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (DateTime)sqlParameter.Value;
	}

	private bool VerifyAccessRightToPrivateItem(UserProfile user)
	{
		if (!user.IsSelf)
		{
			return base.IsSocialAdmin;
		}
		return true;
	}

	internal DateTime SetUsersForRecrawl(DateTime lastSetRecrawlTime)
	{
		DateTime result = (DateTime)SqlDateTime.MinValue;
		List<long> list = new List<long>();
		using (SqlCommand sqlCommand = new SqlCommand("proc_SocialTags_GetChangedUsers"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@lastFetchedTime", SqlDbType.DateTime).Value = lastSetRecrawlTime;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@currentFetchedTime", SqlDbType.DateTime);
			sqlParameter.Direction = ParameterDirection.Output;
			using (SqlDataReader sqlDataReader = base.UserProfileApplicationProxy.SocialDBSqlSession.ExecuteReader(sqlCommand))
			{
				if (sqlDataReader.HasRows)
				{
					int ordinal = sqlDataReader.GetOrdinal("User_RecordID");
					while (sqlDataReader.Read())
					{
						long @int = sqlDataReader.GetInt64(ordinal);
						if (!list.Contains(@int))
						{
							list.Add(@int);
						}
					}
				}
			}
			if (sqlParameter.Value != DBNull.Value && sqlParameter.Value != null)
			{
				result = (DateTime)sqlParameter.Value;
			}
		}
		checked
		{
			if (list.Count > 0)
			{
				int num;
				for (int i = 0; i < list.Count; i += num)
				{
					num = list.Count - i;
					if (num > 1000)
					{
						num = 1000;
					}
					StringBuilder stringBuilder = new StringBuilder();
					foreach (long item in list.GetRange(i, num))
					{
						stringBuilder.Append(item.ToString(CultureInfo.InvariantCulture));
						stringBuilder.Append(';');
					}
					stringBuilder.Remove(stringBuilder.Length - 1, 1);
					using SqlCommand sqlCommand2 = new SqlCommand();
					string dbSchema;
					SqlSession profileDatabaseSqlSession = base.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
					sqlCommand2.CommandType = CommandType.StoredProcedure;
					sqlCommand2.SetCommandText(dbSchema, "profile_SetUsersForRecrawl");
					sqlCommand2.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
					sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					sqlCommand2.Parameters.Add("@recordIDs", SqlDbType.VarChar).Value = stringBuilder.ToString();
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand2);
				}
			}
			return result;
		}
	}
}
