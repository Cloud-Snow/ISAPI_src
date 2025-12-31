using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the abstract class for all profile objects (including UserProfile and OrganizationProfile).</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class ProfileBase
{
	internal long m_RecordId;

	internal Guid m_Guid;

	internal byte[] m_bSID;

	private int m_ProfileSubtypeId;

	internal int m_ViewerRights = 1073741824;

	/// <summary>Gets or sets the profile subtype ID.</summary>
	protected int ProfileSubtypeId
	{
		get
		{
			return m_ProfileSubtypeId;
		}
		set
		{
			m_ProfileSubtypeId = value;
		}
	}

	/// <summary>Gets the URL of the public profile page for this profile.</summary>
	public abstract Uri PublicUrl { get; }

	/// <summary>Gets or sets the parent of this profile.</summary>
	public abstract ProfileBase Parent { get; set; }

	/// <summary>Gets or sets the display name of this profile.</summary>
	public abstract string DisplayName { get; set; }

	/// <summary>Gets the manager associated with this profile object.</summary>
	public abstract ProfileManagerBase ProfileManagerBase { get; }

	/// <summary>Gets the profile type for the profile.</summary>
	public abstract ProfileType ProfileType { get; }

	internal abstract UserProfileManager UserProfileManager { get; }

	internal abstract Guid PartitionID { get; }

	/// <summary>Gets the profile's record identifier.</summary>
	public long RecordId => m_RecordId;

	/// <summary>Gets the GUID for this profile.</summary>
	public virtual Guid ID => m_Guid;

	/// <summary>Gets the URL of the organization view page for this profile.</summary>
	public Uri PublicOrganizationViewUrl
	{
		get
		{
			string text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(ProfileManagerBase.UserProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, ProfileManagerBase.PartitionID));
			if (text == null)
			{
				return null;
			}
			text += "/OrganizationView.aspx";
			if (ProfileType == ProfileType.User)
			{
				text = UrlUtility.SafeAppendQueryStringParameter(text, "ProfileType", "User");
				text = UrlUtility.SafeAppendQueryStringParameter(text, "accountname", (string)(this as UserProfile)["AccountName"].Value);
				return new Uri(text);
			}
			if (ProfileType == ProfileType.Organization)
			{
				return new Uri(text + "?ProfileType=Organization&ID=" + RecordId.ToString(CultureInfo.InvariantCulture));
			}
			return new Uri(text);
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileSubtypePropertyManager" /> object for this profile.</summary>
	public ProfileSubtypePropertyManager Properties => ProfilePropertyManager.Get(ProfileManagerBase.UserProfileApplicationProxy, PartitionID).GetProfileSubtypeProperties(ProfileSubtype.Name);

	/// <summary>Gets or sets the profile subtype for this property.</summary>
	public ProfileSubtype ProfileSubtype
	{
		get
		{
			return GetProfileSubtype(ProfileSubtypeManager.Get(ProfileManagerBase.UserProfileApplicationProxy, PartitionID), m_ProfileSubtypeId, ProfileType);
		}
		set
		{
			if (value != null)
			{
				if (!ProfileManagerBase.IsProfileAdmin)
				{
					throw new UnauthorizedAccessException();
				}
				if (ProfileType != value.ProfileType)
				{
					throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs53"));
				}
				m_ProfileSubtypeId = value.SubtypeID;
			}
		}
	}

	/// <summary>Gets the current <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileChangeToken" /> object for the change logs of this profile's ProfileType.</summary>
	public UserProfileChangeToken CurrentChangeToken => new UserProfileChangeToken(ProfileManagerBase.UserProfileApplicationProxy, ProfileManagerBase.PartitionID, ProfileType);

	/// <summary>Returns a bitmask of the viewer's rights to see this profile's data.</summary>
	public int ViewerRights
	{
		get
		{
			if (m_ViewerRights == 1073741824)
			{
				m_ViewerRights = GetViewerRights();
			}
			return m_ViewerRights;
		}
	}

	/// <summary>Returns the values for the specified property of this profile.</summary>
	/// <param name="propName"></param>
	public abstract ProfileValueCollectionBase GetProfileValueCollection(string propName);

	/// <summary>Commits any changes to property values to the data store. </summary>
	public abstract void Commit();

	/// <summary>Returns a value indicating whether the specified user is an owner of the profile.</summary>
	/// <param name="possibleOwner"></param>
	public abstract bool IsProfileOwner(UserProfile possibleOwner);

	/// <summary>Returns a bitmask of the viewer's rights to see this profile's data.</summary>
	protected internal abstract int GetViewerRights();

	/// <summary>Returns changes to this profile that have been recorded in the change log.</summary>
	public abstract UserProfileChangeCollection GetChanges();

	/// <summary>Returns changes to this profile that are recorded at a specified location in the change log.</summary>
	/// <param name="changeToken"></param>
	public abstract UserProfileChangeCollection GetChanges(UserProfileChangeToken changeToken);

	/// <summary>Returns changes to this profile that are defined by the specified query and recorded in the change log.</summary>
	/// <param name="changeQuery"></param>
	public abstract UserProfileChangeCollection GetChanges(ProfileBaseChangeQuery changeQuery);

	internal abstract void BulkPropertiesUpdate(long importExportId, Hashtable properties, string profileId);

	internal abstract void RemoveProfile(long importExportId);

	internal static UserProfileChangeCollection GetChanges(ProfileManagerBase profileManager, int viewerRights, ProfileBaseChangeQuery changeQuery)
	{
		return GetChanges(profileManager, viewerRights, changeQuery, restrictToColleagueChanges: false, fSortDescending: false, null);
	}

	internal static ProfileBaseChange GetOneChange(ProfileManagerBase profileManager, SqlDataReader sqlRecords, bool restrictToColleagueProperties, bool loadProfile, ProfileBase profile)
	{
		ObjectTypes objectTypes = (ObjectTypes)sqlRecords["ObjectType"];
		ProfileBaseChange result = null;
		try
		{
			switch (objectTypes)
			{
			case ObjectTypes.Anniversary:
				result = new UserProfileAnniversaryChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.SingleValueProperty:
			{
				UserProfileSingleValueChange userProfileSingleValueChange = new UserProfileSingleValueChange(profileManager, sqlRecords, loadProfile, profile);
				result = userProfileSingleValueChange;
				if (userProfileSingleValueChange.ChangeType != ChangeTypes.Delete && userProfileSingleValueChange.ChangeType != ChangeTypes.Metadata && userProfileSingleValueChange.NewValue == null && userProfileSingleValueChange.OldValue == null)
				{
					result = null;
				}
				if (restrictToColleagueProperties && !userProfileSingleValueChange.ProfileProperty.IsColleagueEventLog)
				{
					result = null;
				}
				break;
			}
			case ObjectTypes.MultiValueProperty:
			{
				UserProfileMultiValueChange userProfileMultiValueChange = new UserProfileMultiValueChange(profileManager, sqlRecords, loadProfile, profile);
				result = userProfileMultiValueChange;
				if (userProfileMultiValueChange.ChangeType != ChangeTypes.Metadata && userProfileMultiValueChange.ChangedValue == null)
				{
					result = null;
				}
				if (restrictToColleagueProperties && !userProfileMultiValueChange.ProfileProperty.IsColleagueEventLog)
				{
					result = null;
				}
				break;
			}
			case ObjectTypes.SiteMembership:
				result = new UserProfileSiteMembershipChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.DLMembership:
				result = new UserProfileMembershipChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.Colleague:
				result = new UserProfileColleagueChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.QuickLink:
			case ObjectTypes.PersonalizationSite:
				result = new UserProfileLinkItemChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.UserProfile:
				result = new UserProfileChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.WebLog:
				result = new UserProfileWebLogChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.Custom:
				result = new UserProfileCustomChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.OrganizationProfile:
				result = new OrganizationProfileChange(profileManager, sqlRecords, loadProfile, profile);
				break;
			case ObjectTypes.OrganizationMembership:
				result = ((!(profileManager is OrganizationProfileManager)) ? ((ProfileBaseChange)new UserProfileOrganizationMembershipChange(profileManager, sqlRecords, loadProfile, profile)) : ((ProfileBaseChange)new OrganizationProfileMembershipChange(profileManager, sqlRecords, loadProfile, profile)));
				break;
			default:
				ULS.SendTraceTag(1647737458u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Unexpected ObjectType while loading UserProfile changes (ObjectTypes = {0}).", (int)objectTypes);
				break;
			}
		}
		catch (MemberGroupNotFoundException ex)
		{
			ULS.SendTraceTag(1647737459u, ULSCat.msoulscat_userprofile_cs, ULSTraceLevel.Verbose, "UserProfile.GetOneChange: Encountered a change event without a backing MemberGroup: {0}.", ex);
		}
		catch (PropertyNotDefinedException ex2)
		{
			ULS.SendTraceTag(1647737460u, ULSCat.msoulscat_userprofile_cs, ULSTraceLevel.Verbose, "UserProfile.GetOneChange: Encountered a change event without a backing profile property: {0}.", ex2);
		}
		catch (UserNotFoundException)
		{
		}
		return result;
	}

	internal static UserProfileChangeCollection GetChanges(ProfileManagerBase profileManager, int viewerRights, ProfileBaseChangeQuery changeQuery, bool restrictToColleagueChanges, bool fSortDescending, ProfileBase profile)
	{
		UserProfileChangeCollection userProfileChangeCollection = new UserProfileChangeCollection(changeQuery.ChangeTokenStart, isCountLimited: false);
		if (changeQuery.m_changeTypeMask == 0 && changeQuery.m_objectTypeMask == 0)
		{
			return userProfileChangeCollection;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = profileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(profileManager.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, (profileManager is OrganizationProfileManager) ? "profile_GetOrganizationEvents" : "profile_GetUserEvents");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = profileManager.PartitionID;
		if (profile != null)
		{
			sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = profile.RecordId;
		}
		sqlCommand.Parameters.Add("@ViewerRights", SqlDbType.Int).Value = viewerRights;
		if (changeQuery.ChangeTokenStart.EventId > 0)
		{
			sqlCommand.Parameters.Add("@MinEventId", SqlDbType.BigInt).Value = changeQuery.ChangeTokenStart.EventId.ToString(CultureInfo.InvariantCulture);
		}
		else
		{
			sqlCommand.Parameters.Add("@MinEventTime", SqlDbType.DateTime).Value = changeQuery.ChangeTokenStart.ChangeTime;
		}
		sqlCommand.Parameters.Add("@ChangeTypeMask", SqlDbType.Int).Value = changeQuery.m_changeTypeMask;
		sqlCommand.Parameters.Add("@ObjectTypeMask", SqlDbType.Int).Value = changeQuery.m_objectTypeMask;
		sqlCommand.Parameters.Add("@SortDescending", SqlDbType.Int).Value = (fSortDescending ? 1 : 0);
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			UserProfileChangeToken changeTokenStart = changeQuery.ChangeTokenStart;
			if (sqlDataReader.Read())
			{
				long @int = sqlDataReader.GetInt64(1);
				if (changeTokenStart.EventId < @int && changeTokenStart.EventId != 0)
				{
					throw new ChangeTokenTooEarlyException(@int, StringResourceManager.GetString("Exception_UserProfile_cs36"));
				}
			}
			else if (changeTokenStart.EventId != 0)
			{
				throw new ChangeTokenTooEarlyException(StringResourceManager.GetString("Exception_UserProfile_cs36"));
			}
			int num = 0;
			if (sqlDataReader.NextResult())
			{
				Microsoft.Office.Server.UserProfiles.SiteACLValidator<ProfileBaseChange> siteACLValidator = null;
				List<ProfileBaseChange> list = new List<ProfileBaseChange>();
				while (sqlDataReader.Read())
				{
					num = checked(num + 1);
					ProfileBaseChange oneChange = GetOneChange(profileManager, sqlDataReader, restrictToColleagueChanges, profile == null, profile);
					if (oneChange == null)
					{
						continue;
					}
					if (oneChange is UserProfileSiteMembershipChange userProfileSiteMembershipChange && (viewerRights & 0x10) == 0 && (!profileManager.IgnoreUserPrivacy || !profileManager.IsProfileAdmin))
					{
						if (siteACLValidator == null)
						{
							siteACLValidator = new Microsoft.Office.Server.UserProfiles.SiteACLValidator<ProfileBaseChange>();
						}
						siteACLValidator.AddSite(userProfileSiteMembershipChange.SourceReference, userProfileSiteMembershipChange);
						list.Add(oneChange);
					}
					if (oneChange is UserProfileWebLogChange userProfileWebLogChange && (viewerRights & 0x10) == 0 && (!profileManager.IgnoreUserPrivacy || !profileManager.IsProfileAdmin))
					{
						using SPSite sPSite = new SPSite(userProfileWebLogChange.PermaLink);
						string text = sPSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
						if (!string.IsNullOrEmpty(text))
						{
							if (siteACLValidator == null)
							{
								siteACLValidator = new Microsoft.Office.Server.UserProfiles.SiteACLValidator<ProfileBaseChange>();
							}
							siteACLValidator.AddSite(text, userProfileWebLogChange);
							list.Add(userProfileWebLogChange);
						}
					}
					userProfileChangeCollection.Add(oneChange);
				}
				if (siteACLValidator != null)
				{
					foreach (ProfileBaseChange item in siteACLValidator.TrimmedMemberships())
					{
						list.Remove(item);
					}
					foreach (ProfileBaseChange item2 in list)
					{
						userProfileChangeCollection.Remove(item2);
					}
				}
			}
			userProfileChangeCollection.ActualNumberOfChangesReturned = num;
			return userProfileChangeCollection;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1647737462u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfile.GetChanges() Exception (RecordId = '{0}'): {1}", profile?.RecordId ?? (-1), ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_cs31"));
		}
	}

	public byte[] SID()
	{
		return m_bSID;
	}

	internal bool CheckEditPermission(UserProfile profile)
	{
		if (profile == null)
		{
			return false;
		}
		if (profile.IsProfileAdmin)
		{
			return true;
		}
		if (!Microsoft.Office.Server.UserProfiles.SPSocialPermissionProvider.VerifyAppAccess(SPAppPrincipalPermissionKind.Write))
		{
			return false;
		}
		if (this is UserProfile userProfile)
		{
			if (userProfile.IsSelf)
			{
				return true;
			}
			string text = userProfile["Assistant"].Value as string;
			string value = profile["AccountName"].Value as string;
			if (!string.IsNullOrEmpty(text) && text.Equals(value, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	internal static ProfileSubtype GetProfileSubtype(ProfileSubtypeManager profileSubtypeManager, int profileSubtypeId, ProfileType profileType)
	{
		ProfileSubtype profileSubtype = profileSubtypeManager.GetProfileSubtype(profileSubtypeId);
		if (profileSubtype == null)
		{
			profileSubtype = profileSubtypeManager.GetProfileSubtype(ProfileSubtypeManager.GetDefaultProfileName(profileType));
		}
		return profileSubtype;
	}

	/// <summary>Determines whether the specified object is identical to the current profile.</summary>
	/// <param name="obj"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object obj)
	{
		if (!(obj is ProfileBase profileBase))
		{
			return false;
		}
		if (profileBase.ProfileType == ProfileType)
		{
			return profileBase.RecordId == RecordId;
		}
		return false;
	}

	/// <summary>Returns the hash code for the unique identifier of this profile.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return ID.GetHashCode();
	}

	/// <summary>Instantiates a profile object.</summary>
	protected ProfileBase()
	{
	}
}
