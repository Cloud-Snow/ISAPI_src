using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.ClaimProviders;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[ValidationProperty("Profiles")]
public class ProfilesEditor : EntityEditorWithPicker
{
	private Hashtable m_moreMatches = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));

	private UserProfileManager m_userProfileManager;

	private OrganizationProfileManager m_organizationProfileManager;

	private MemberGroupManager m_groupManager;

	private string m_strApplicationId;

	private string viewStateSearchFlags = "_$SearchFlags$_";

	private string defaultProfileType = "_$DefaultProfileType$_";

	internal Guid CurrentPartitionID => CurrentUserProfileApplicationProxy.GetRawPartitionID(SPServiceContext.Current.SiteSubscriptionId);

	internal UserProfileApplicationProxy CurrentUserProfileApplicationProxy
	{
		get
		{
			if (SPContext.Current.Site.WebApplication.IsAdministrationWebApplication && ApplicationID != null)
			{
				Guid guid = new Guid(ApplicationID);
				Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
				if (value != null)
				{
					foreach (UserProfileApplication application in value.Applications)
					{
						if (guid == application.Id)
						{
							return UserProfileApplicationProxy.GetProxy(application);
						}
					}
				}
			}
			return UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
		}
	}

	public ProfileSearchFlags ProfileSearchFlags
	{
		get
		{
			if (ViewState[viewStateSearchFlags] == null)
			{
				return ProfileSearchFlags.User | ProfileSearchFlags.Organization;
			}
			return (ProfileSearchFlags)ViewState[viewStateSearchFlags];
		}
		set
		{
			ViewState[viewStateSearchFlags] = value;
		}
	}

	public ProfileType DefaultProfileType
	{
		get
		{
			if (ViewState[defaultProfileType] == null)
			{
				return ProfileType.Organization;
			}
			return (ProfileType)ViewState[defaultProfileType];
		}
		set
		{
			ViewState[viewStateSearchFlags] = value;
		}
	}

	public List<ProfileBase> Profiles
	{
		get
		{
			ArrayList resolvedEntities = base.ResolvedEntities;
			List<ProfileBase> list = new List<ProfileBase>();
			foreach (PickerEntity item in resolvedEntities)
			{
				ProfileBase profileBase = null;
				ClaimProvider.GetProfileIdentityFromPickerEntityKey(item.Key, out var profileType, out var profileIdentity);
				switch (profileType)
				{
				case ProfileType.User:
					profileBase = (GetProfileManager(ProfileType.User) as UserProfileManager).GetUserProfile(profileIdentity);
					break;
				case ProfileType.Organization:
					profileBase = (GetProfileManager(ProfileType.Organization) as OrganizationProfileManager).GetOrganizationProfile(new Guid(profileIdentity));
					break;
				case ProfileType.Group:
				{
					long recordId = long.Parse(profileIdentity, CultureInfo.InvariantCulture);
					profileBase = (GetProfileManager(ProfileType.Group) as MemberGroupManager).GetProfile(recordId);
					break;
				}
				}
				if (profileBase != null)
				{
					list.Add(profileBase);
				}
			}
			return list;
		}
	}

	internal string ApplicationID
	{
		get
		{
			if (m_strApplicationId == null && SPContext.Current.Site.WebApplication.IsAdministrationWebApplication && SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID") != null)
			{
				m_strApplicationId = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
			}
			return m_strApplicationId;
		}
		set
		{
			m_strApplicationId = value;
		}
	}

	protected override string DefaultCheckButtonImageName => "/_layouts/images/checknames.png";

	public ProfilesEditor()
	{
	}

	private ProfileManagerBase GetProfileManager(ProfileType profileType)
	{
		switch (profileType)
		{
		case ProfileType.User:
			if (m_userProfileManager == null)
			{
				m_userProfileManager = new UserProfileManager(CurrentUserProfileApplicationProxy, CurrentPartitionID);
			}
			return m_userProfileManager;
		case ProfileType.Organization:
			if (m_organizationProfileManager == null)
			{
				m_organizationProfileManager = new OrganizationProfileManager(CurrentUserProfileApplicationProxy, CurrentPartitionID);
			}
			return m_organizationProfileManager;
		case ProfileType.Group:
			if (m_groupManager == null)
			{
				m_groupManager = new MemberGroupManager(GetProfileManager(ProfileType.User) as UserProfileManager);
			}
			return m_groupManager;
		default:
			ULS.SendTraceTag(1701148464u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Unknown profileType '{0}'.", profileType);
			return null;
		}
	}

	public void Clear()
	{
		base.ResolvedEntities.Clear();
	}

	public void AddRange(ProfileBase[] profiles)
	{
		if (profiles == null)
		{
			return;
		}
		ArrayList arrayList = new ArrayList(base.ResolvedEntities);
		foreach (ProfileBase profileBase in profiles)
		{
			if (profileBase != null)
			{
				PickerEntity pickerEntity = new PickerEntity();
				ClaimProvider.FillPickerEntity(profileBase, pickerEntity);
				arrayList.Add(pickerEntity);
			}
		}
		UpdateEntities(arrayList);
	}

	public override PickerEntity ValidateEntity(PickerEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (entity.IsResolved)
		{
			return entity;
		}
		string text = entity.Key;
		if (text.StartsWith("User:", StringComparison.Ordinal))
		{
			text = text.Remove(0, "User:".Length);
		}
		else if (text.StartsWith("Organization:", StringComparison.Ordinal))
		{
			text = entity.DisplayText;
		}
		SortedList sortedList = new SortedList();
		ProfileSearchManager profileSearchManager = ProfileSearchManager.GetProfileSearchManager(CurrentUserProfileApplicationProxy, CurrentPartitionID);
		string[] searchPatterns = text.Split(' ');
		ProfileBase[] array = profileSearchManager.Search(searchPatterns, ProfileSearchFlags);
		if (array.Length == 0)
		{
			entity.Description = StringResourceManager.GetString(LocStringId.ProfilesSearch_NoSearchResult_Error);
		}
		else if (array.Length == 1)
		{
			entity = new PickerEntity();
			ClaimProvider.FillPickerEntity(array[0], entity);
		}
		else
		{
			entity.Description = StringResourceManager.GetString(LocStringId.ProfilesSearch_NoSearchResult_Error);
			ProfileBase[] array2 = array;
			foreach (ProfileBase profile in array2)
			{
				PickerEntity pickerEntity = new PickerEntity();
				ClaimProvider.FillPickerEntity(profile, pickerEntity);
				if (pickerEntity != null)
				{
					sortedList.Add(pickerEntity.Key, pickerEntity);
				}
			}
			PickerEntity[] array3 = (PickerEntity[])Array.CreateInstance(typeof(PickerEntity), sortedList.Count);
			sortedList.Values.CopyTo(array3, 0);
			m_moreMatches[entity.Key] = array3;
		}
		return entity;
	}

	protected override PickerEntity[] ResolveErrorBySearch(string unresolvedText)
	{
		return (PickerEntity[])m_moreMatches[unresolvedText];
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		base.PickerDialogType = typeof(ProfilesPickerDialog);
		base.CustomProperty = ApplicationID;
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
	}
}
