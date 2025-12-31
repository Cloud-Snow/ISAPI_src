using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class FollowMultiplePeopleBasePage : PersonalAdminPage
{
	protected ClientPeoplePicker followPeoplePicker;

	protected Button followButton;

	protected PageLevelError followError;

	protected string m_strFollowedPeople;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		UserProfile myProfile = ((IPersonalPage)Page).MyProfile;
		if (!myProfile.CanPersonalize)
		{
			string url = ResourceFilePath.LayoutsPageUrlWithSubWeb("AccessDenied.aspx");
			SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		followPeoplePicker.SetFocus = true;
	}

	protected bool ButtonSave()
	{
		try
		{
			UserProfileManager userProfileManager = ProfileLoader.GetProfileLoader().GetUserProfileManager();
			PeopleManager peopleManager = new PeopleManager();
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			followPeoplePicker.Validate();
			if (followPeoplePicker.IsValid)
			{
				foreach (PickerEntity allEntity in followPeoplePicker.AllEntities)
				{
					try
					{
						UserProfile userProfile = userProfileManager.GetUserProfile(allEntity.Key);
						dictionary[allEntity.Key] = userProfile.AccountName;
					}
					catch (UserNotFoundException)
					{
						followError.ErrorText = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.FollowMultiplePeople_UserNotFound), new object[1] { allEntity.DisplayText });
						break;
					}
				}
				if (followError.ErrorText.Length == 0)
				{
					int num = checked(peopleManager.MyFollowingCount + followPeoplePicker.AllEntities.Count - userProfileManager.UserProfileApplicationProxy.PeopleFollowingLimit);
					if (num > 0)
					{
						followError.ErrorText = string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Utilities.SPLocUtility.GetLocalizedCountValue(StringResourceManager.GetString(LocStringId.FollowMultiplePeople_OverLimit), StringResourceManager.GetString(LocStringId.FollowMultiplePeople_OverLimitIntervals), num), new object[1] { num });
					}
					else
					{
						bool flag = true;
						foreach (PickerEntity allEntity2 in followPeoplePicker.AllEntities)
						{
							try
							{
								peopleManager.Follow(allEntity2.Key);
							}
							catch (PrivacyItemExistsException)
							{
							}
							catch (Exception ex3)
							{
								ULS.SendTraceTag(1070483u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Silently ignored: failed to follow {0} from dialog after checking for user profile existence and limit: {1}.", allEntity2.Key, ex3);
								continue;
							}
							if (flag)
							{
								m_strFollowedPeople = string.Empty;
								flag = false;
							}
							else
							{
								m_strFollowedPeople += ",";
							}
							m_strFollowedPeople += dictionary[allEntity2.Key];
						}
					}
				}
			}
		}
		catch
		{
			followError.ErrorText = StringResourceManager.GetString(LocStringId.QuickLinks_FollowMultiplePeopleInvalidPersonError_Text);
		}
		if (followPeoplePicker.IsValid)
		{
			return followError.ErrorText.Length == 0;
		}
		return false;
	}
}
