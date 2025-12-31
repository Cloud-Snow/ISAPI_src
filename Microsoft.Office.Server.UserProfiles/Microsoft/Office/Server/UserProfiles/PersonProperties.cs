using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.Client;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "9A467BF8-BBFB-4A76-9C41-0753ECF7218F", FactoryType = typeof(PersonPropertiesObjectFactory), ObjectIdentityPropertyName = "CanonicalId")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class PersonProperties
{
	private UserProfile m_person;

	private bool m_currentlyFollowing;

	[ClientCallable]
	public string DisplayName
	{
		get
		{
			try
			{
				return m_person.DisplayName;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480213u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.DisplayName:Exception:{0}", ex.ToString());
				throw;
			}
		}
		set
		{
			m_person.DisplayName = value;
		}
	}

	[ClientCallable]
	public Uri UserUrl
	{
		get
		{
			try
			{
				return m_person.PublicUrl;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480214u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.UserUrl:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public Uri PictureUrl
	{
		get
		{
			try
			{
				string text = (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos ? m_person.ValidatedPictureUrlWithParameters : ((string)m_person["PictureURL"].Value));
				return string.IsNullOrEmpty(text) ? null : new Uri(text);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480215u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.PictureUrl:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public string AccountName
	{
		get
		{
			try
			{
				return m_person.AccountName;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480216u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.AccountName:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public string Title
	{
		get
		{
			try
			{
				return (string)m_person["Title"].Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480217u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.Title:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public string Email
	{
		get
		{
			try
			{
				return (string)m_person["WorkEmail"].Value;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480218u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.Email:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public string LatestPost
	{
		get
		{
			try
			{
				if (m_person.Properties.GetPropertyByName("SPS-StatusNotes") == null)
				{
					return null;
				}
				string text = (string)m_person["SPS-StatusNotes"].Value;
				return (string.IsNullOrWhiteSpace(text) || text.Equals("5E9079CA-7072-4E9D-9846-30FE8743FE6B", StringComparison.OrdinalIgnoreCase)) ? null : text;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480219u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.LatestPost:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public bool IsFollowed => m_currentlyFollowing;

	public string CanonicalId
	{
		get
		{
			try
			{
				return PersonPropertiesObjectFactory.GetPersonPropertiesCanonicalId(this);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480220u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.CanonicalId:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public string PersonalUrl
	{
		get
		{
			try
			{
				return m_person.PersonalUrl.AbsoluteUri;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480221u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.PersonalUrl:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public IEnumerable<string> DirectReports
	{
		get
		{
			try
			{
				return GetAccountNamesForUserProfiles(m_person.GetDirectReports());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480222u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.DirectReports:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public IEnumerable<string> ExtendedReports
	{
		get
		{
			try
			{
				return GetAccountNamesForUserProfiles(m_person.GetExtendedReports());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480223u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.ExtendedReports:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public IEnumerable<string> ExtendedManagers
	{
		get
		{
			try
			{
				return GetAccountNamesForUserProfiles(m_person.GetManagers());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480224u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.ExtendedManagers:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public IEnumerable<string> Peers
	{
		get
		{
			try
			{
				return GetAccountNamesForUserProfiles(m_person.GetPeers());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480225u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.Peers:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	[ClientCallable]
	public IDictionary<string, string> UserProfileProperties
	{
		get
		{
			try
			{
				Dictionary<string, string> dictionary = new Dictionary<string, string>();
				foreach (ProfileSubtypeProperty property in m_person.Properties)
				{
					UserProfileValueCollection userProfileValueCollection = m_person[property.Name];
					if (IsViewableByCaller(userProfileValueCollection))
					{
						dictionary.Add(property.Name, PropertyValueDescription(userProfileValueCollection));
					}
				}
				return dictionary;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2480226u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PersonProperties.UserProfileProperties:Exception:{0}", ex.ToString());
				throw;
			}
		}
	}

	internal PersonProperties(UserProfile profile, bool following)
	{
		if (profile == null)
		{
			throw new ArgumentNullException("profile");
		}
		m_person = profile;
		m_currentlyFollowing = following;
	}

	private static IEnumerable<string> GetAccountNamesForUserProfiles(UserProfile[] users)
	{
		if (users == null)
		{
			return new List<string>();
		}
		List<string> list = new List<string>(users.Length);
		foreach (UserProfile userProfile in users)
		{
			list.Add(userProfile.AccountName);
		}
		return list;
	}

	private bool IsViewableByCaller(UserProfileValueCollection propValues)
	{
		if (PeopleManager.IsPersonCurrentUser(m_person))
		{
			return true;
		}
		return propValues.PrivacyCheck(Privacy.Public);
	}

	private static string PropertyValueDescription(UserProfileValueCollection valueCollection)
	{
		if (valueCollection == null || valueCollection.Count == 0)
		{
			return string.Empty;
		}
		if (valueCollection.ProfileSubtypeProperty.Name.Equals("SID", StringComparison.OrdinalIgnoreCase))
		{
			return valueCollection.Value.ToString();
		}
		if (valueCollection.ProfileSubtypeProperty.CoreProperty.Type == "timezone")
		{
			SPTimeZone sPTimeZone = (SPTimeZone)valueCollection[0];
			return sPTimeZone.Description;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (object item in valueCollection)
		{
			stringBuilder.AppendFormat("{0}|", item ?? string.Empty);
		}
		if (stringBuilder.Length > 0)
		{
			stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
		}
		return stringBuilder.ToString();
	}
}
