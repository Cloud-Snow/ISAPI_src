using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Creates and retrieves a user's colleague and keyword suggestions.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SuggestionManager
{
	internal UserProfile m_userProfile;

	private bool m_bSuggestionsInitialized;

	private Suggestion[] m_keywordsSuggested;

	private Suggestion[] m_keywordsRejected;

	private Suggestion[] m_colleaguesSuggested;

	private Suggestion[] m_colleaguesRejected;

	private Suggestion[] m_analyticsColleaguesSuggested;

	private Suggestion[] m_analyticsColleaguesRejected;

	private bool m_bSocialTermSuggestionsInitialized;

	private int m_lastFetchedSocialTermSuggestionsLimit;

	private SocialTerm[] m_socialTermsSuggested;

	internal Guid PartitionID => m_userProfile.PartitionID;

	internal SuggestionManager(UserProfile userProfile, bool bypassSecurity)
	{
		if (!bypassSecurity)
		{
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForWrite(userProfile);
			Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateCanPersonalize(userProfile);
		}
		if (userProfile == null)
		{
			throw new ArgumentNullException("userProfile");
		}
		m_userProfile = userProfile;
	}

	/// <summary>Adds a suggestion for the user with the specified type, string, and weight.</summary>
	/// <param name="type">Either a keyword or the account name of a colleague.</param>
	/// <param name="suggestion"></param>
	/// <param name="weight"></param>
	public Suggestion Add(SuggestionType type, string suggestion, double weight)
	{
		return Add(type, suggestion, weight, SuggestionStatus.Suggested);
	}

	/// <summary>Adds a suggestion for the user with the specified type, string, weight, and status.</summary>
	/// <param name="type"></param>
	/// <param name="suggestion">Either a keyword or the account name of a colleague.</param>
	/// <param name="weight"></param>
	/// <param name="status"></param>
	public Suggestion Add(SuggestionType type, string suggestion, double weight, SuggestionStatus status)
	{
		if (string.IsNullOrEmpty(suggestion))
		{
			throw new ArgumentNullException("suggestion");
		}
		if (weight < 0.0)
		{
			throw new ArgumentOutOfRangeException("weight");
		}
		if (suggestion.Length > 256)
		{
			throw new ArgumentOutOfRangeException("suggestion");
		}
		return new Suggestion(this, m_userProfile.RecordId, type, suggestion, weight, status);
	}

	/// <summary>Adds multiple suggestions for the user with a single specified type and with the specified string and weights.</summary>
	/// <param name="type"></param>
	/// <param name="suggestions"></param>
	public void AddMultiple(SuggestionType type, KeyValuePair<string, double>[] suggestions)
	{
		if (suggestions == null)
		{
			throw new ArgumentNullException("suggestions");
		}
		Hashtable hashtable = new Hashtable();
		Hashtable hashtable2 = new Hashtable();
		Suggestion[] suggestions2 = GetSuggestions(type, SuggestionStatus.Suggested);
		foreach (Suggestion suggestion in suggestions2)
		{
			hashtable[suggestion.Value] = suggestion;
		}
		Suggestion[] suggestions3 = GetSuggestions(type, SuggestionStatus.Rejected);
		foreach (Suggestion suggestion2 in suggestions3)
		{
			hashtable2[suggestion2.Value] = suggestion2;
		}
		foreach (object obj in suggestions)
		{
			if (obj == null)
			{
				continue;
			}
			KeyValuePair<string, double> keyValuePair = (KeyValuePair<string, double>)obj;
			if (!string.IsNullOrEmpty(keyValuePair.Key) && keyValuePair.Key.Length <= 256 && !hashtable2.ContainsKey(keyValuePair.Key))
			{
				if (hashtable.ContainsKey(keyValuePair.Key))
				{
					Suggestion suggestion3 = (Suggestion)hashtable[keyValuePair.Key];
					suggestion3.Weight = keyValuePair.Value;
					suggestion3.Commit();
				}
				else
				{
					Suggestion value = Add(type, keyValuePair.Key, keyValuePair.Value);
					hashtable.Add(keyValuePair.Key, value);
				}
			}
		}
	}

	public void DeleteAllSuggested(SuggestionType type)
	{
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_userProfile.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_suggestions_deletemultiple");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_userProfile.PartitionID;
			sqlCommand.Parameters.Add("@Type", SqlDbType.TinyInt).Value = type;
			sqlCommand.Parameters.Add("@Status", SqlDbType.TinyInt).Value = SuggestionStatus.Suggested;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = m_userProfile.RecordId;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2959133u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SuggestionManager.DeleteAllSuggested:Exception:{0}", ex.ToString());
			throw;
		}
	}

	/// <summary>Retrieves the user's suggestions with the specified type and status.</summary>
	/// <param name="type"></param>
	/// <param name="status"></param>
	public Suggestion[] GetSuggestions(SuggestionType type, SuggestionStatus status)
	{
		if (!m_bSuggestionsInitialized)
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_userProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_Suggestions_Get");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_userProfile.RecordId;
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			List<Suggestion> list = new List<Suggestion>();
			List<Suggestion> list2 = new List<Suggestion>();
			List<Suggestion> list3 = new List<Suggestion>();
			List<Suggestion> list4 = new List<Suggestion>();
			List<Suggestion> list5 = new List<Suggestion>();
			List<Suggestion> list6 = new List<Suggestion>();
			while (sqlDataReader.Read())
			{
				SuggestionStatus suggestionStatus = (SuggestionStatus)(byte)sqlDataReader["Status"];
				SuggestionType suggestionType = (SuggestionType)(byte)sqlDataReader["Type"];
				Suggestion item = new Suggestion(this, (long)sqlDataReader["RecordId"], (long)sqlDataReader["Id"], suggestionType, (string)sqlDataReader["Suggestion"], (double)sqlDataReader["Weight"], suggestionStatus, (DateTime)sqlDataReader["Created"]);
				if (suggestionType == SuggestionType.Colleague && suggestionStatus == SuggestionStatus.Suggested)
				{
					list3.Add(item);
				}
				else if (suggestionType == SuggestionType.Colleague && suggestionStatus == SuggestionStatus.Rejected)
				{
					list4.Add(item);
				}
				else if (suggestionType == SuggestionType.AnalyticsColleague && suggestionStatus == SuggestionStatus.Suggested)
				{
					list5.Add(item);
				}
				else if (suggestionType == SuggestionType.AnalyticsColleague && suggestionStatus == SuggestionStatus.Rejected)
				{
					list6.Add(item);
				}
				else if (suggestionType == SuggestionType.Keyword && suggestionStatus == SuggestionStatus.Suggested)
				{
					list.Add(item);
				}
				else if (suggestionType == SuggestionType.Keyword && suggestionStatus == SuggestionStatus.Rejected)
				{
					list2.Add(item);
				}
			}
			m_keywordsSuggested = list.ToArray();
			m_keywordsRejected = list2.ToArray();
			m_colleaguesSuggested = list3.ToArray();
			m_colleaguesRejected = list4.ToArray();
			m_analyticsColleaguesSuggested = list5.ToArray();
			m_analyticsColleaguesRejected = list6.ToArray();
			m_bSuggestionsInitialized = true;
		}
		if (type == SuggestionType.Colleague && status == SuggestionStatus.Suggested)
		{
			return m_colleaguesSuggested;
		}
		if (type == SuggestionType.Colleague && status == SuggestionStatus.Rejected)
		{
			return m_colleaguesRejected;
		}
		if (type == SuggestionType.AnalyticsColleague && status == SuggestionStatus.Suggested)
		{
			return m_analyticsColleaguesSuggested;
		}
		if (type == SuggestionType.AnalyticsColleague && status == SuggestionStatus.Rejected)
		{
			return m_analyticsColleaguesRejected;
		}
		if (type == SuggestionType.Keyword && status == SuggestionStatus.Suggested)
		{
			return m_keywordsSuggested;
		}
		if (type == SuggestionType.Keyword && status == SuggestionStatus.Rejected)
		{
			return m_keywordsRejected;
		}
		throw new ArgumentOutOfRangeException();
	}

	internal void ResetArrayCache()
	{
		m_bSuggestionsInitialized = false;
	}

	internal SocialTerm[] GetSocialTermSuggestions(int suggestionsLimit)
	{
		if (!m_bSocialTermSuggestionsInitialized || (m_lastFetchedSocialTermSuggestionsLimit != 0 && (suggestionsLimit == 0 || suggestionsLimit > m_lastFetchedSocialTermSuggestionsLimit)))
		{
			List<SocialTerm> list = new List<SocialTerm>();
			Uri publicUrl = m_userProfile.PublicUrl;
			if (publicUrl != null)
			{
				SocialTagManager socialTagManager = new SocialTagManager(m_userProfile.UserProfileManager.UserProfileApplicationProxy, m_userProfile.UserProfileManager.PartitionID);
				list.AddRange(socialTagManager.GetTerms(publicUrl, suggestionsLimit));
			}
			m_socialTermsSuggested = list.ToArray();
			m_lastFetchedSocialTermSuggestionsLimit = suggestionsLimit;
			m_bSocialTermSuggestionsInitialized = true;
		}
		return m_socialTermsSuggested;
	}
}
