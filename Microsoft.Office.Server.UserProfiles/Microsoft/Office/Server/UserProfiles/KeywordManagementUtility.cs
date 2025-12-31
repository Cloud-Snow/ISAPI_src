using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal sealed class KeywordManagementUtility
{
	internal UserProfile m_userProfile;

	private Hashtable m_htResponsibility;

	private Hashtable m_htInterests;

	internal UserProfile CurrentUser => m_userProfile;

	private Hashtable ResponsibilityTable
	{
		get
		{
			if (m_htResponsibility == null)
			{
				m_htResponsibility = new Hashtable();
				UserProfileValueCollection userProfileValueCollection = CurrentUser["SPS-Responsibility"];
				for (int i = 0; i < userProfileValueCollection.Count; i = checked(i + 1))
				{
					if (userProfileValueCollection[i] != null && !m_htResponsibility.ContainsKey(userProfileValueCollection[i].ToString()))
					{
						m_htResponsibility.Add(userProfileValueCollection[i].ToString(), userProfileValueCollection[i]);
					}
				}
			}
			return m_htResponsibility;
		}
	}

	private Hashtable InterestsTable
	{
		get
		{
			if (m_htInterests == null)
			{
				m_htInterests = new Hashtable();
				UserProfileValueCollection userProfileValueCollection = CurrentUser["SPS-Interests"];
				for (int i = 0; i < userProfileValueCollection.Count; i = checked(i + 1))
				{
					if (userProfileValueCollection[i] != null && !m_htInterests.ContainsKey(userProfileValueCollection[i].ToString()))
					{
						m_htInterests.Add(userProfileValueCollection[i].ToString(), userProfileValueCollection[i]);
					}
				}
			}
			return m_htInterests;
		}
	}

	internal KeywordManagementUtility(UserProfile userProfile)
	{
		if (userProfile == null)
		{
			throw new ArgumentNullException("userProfile");
		}
		m_userProfile = userProfile;
	}

	internal string[] GetKeywordSuggestions(bool fRemoveExistingResponsibility, bool fRemoveExistingInterests)
	{
		return GetKeywordSuggestions(fRemoveExistingResponsibility, fRemoveExistingInterests, 0);
	}

	internal string[] GetKeywordSuggestions(bool fRemoveExistingResponsibility, bool fRemoveExistingInterests, int numSuggestions)
	{
		List<string> list = new List<string>();
		Hashtable hashtable = new Hashtable();
		int num = numSuggestions / 6;
		List<string> list2 = new List<string>();
		bool flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation);
		if (!flag)
		{
			SocialTerm[] socialTermSuggestions = CurrentUser.Suggestions.GetSocialTermSuggestions(num);
			SocialTerm[] array = socialTermSuggestions;
			foreach (SocialTerm socialTerm in array)
			{
				if ((!fRemoveExistingResponsibility || !IsExistingResponsibility(socialTerm.Term.Name)) && (!fRemoveExistingInterests || !IsExistingInterest(socialTerm.Term.Name)))
				{
					list2.Add(socialTerm.Term.Name);
					hashtable.Add(socialTerm.Term.Name, socialTerm.Term.Name);
					if (num > 0 && list2.Count == num)
					{
						break;
					}
				}
			}
		}
		Suggestion[] suggestions = CurrentUser.Suggestions.GetSuggestions(SuggestionType.Keyword, SuggestionStatus.Suggested);
		Suggestion[] array2 = suggestions;
		foreach (Suggestion suggestion in array2)
		{
			string value = suggestion.Value;
			value = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.ReplaceBadMetadataCharacters(value);
			if ((!fRemoveExistingResponsibility || !IsExistingResponsibility(value)) && (!fRemoveExistingInterests || !IsExistingInterest(value)) && !hashtable.ContainsKey(value))
			{
				list.Add(value);
				if (numSuggestions > 0 && checked(list.Count + list2.Count) == numSuggestions)
				{
					break;
				}
			}
		}
		if (!flag)
		{
			list.AddRange(list2);
		}
		return list.ToArray();
	}

	private bool IsExistingResponsibility(string resp)
	{
		return ResponsibilityTable.ContainsKey(resp);
	}

	private bool IsExistingInterest(string interest)
	{
		return InterestsTable.ContainsKey(interest);
	}
}
