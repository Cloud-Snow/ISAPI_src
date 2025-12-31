using System.Globalization;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.UserProfiles;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

public sealed class WopiMySiteInfoNode : Control, IFormDelegateControlSource
{
	void IFormDelegateControlSource.OnFormInit(object objOfInterest)
	{
	}

	void IFormDelegateControlSource.OnFormSave(object objOfInterest)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("WopiMySiteInfoNode OnFormSave", 5252635u, 5252639u, 6882387u);
		if (objOfInterest == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(5252636u, "WopiMySiteInfoNode OnFormSave Failed: objOfInterest is null.");
		}
		else if (objOfInterest is bool[] array && !array[0])
		{
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			if (profileLoader == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(6882385u, "WopiMySiteInfoNode OnFormSave profileLoader is null");
				return;
			}
			UserProfile userProfile = profileLoader.GetUserProfile();
			if (userProfile == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(6882386u, "WopiMySiteInfoNode OnFormSave userProfile is null");
				return;
			}
			ProfileValueCollectionBase profileValueCollection = userProfile.GetProfileValueCollection("OfficeGraphEnabled");
			if (profileValueCollection != null && profileValueCollection.Count > 0 && profileValueCollection[0] != null)
			{
				array[0] = (bool)profileValueCollection[0];
			}
			else
			{
				array[0] = true;
			}
			sPReliabilityMonitor.Success();
		}
		else if (objOfInterest is object[] array2)
		{
			int num = array2.Length;
			if (num == 4)
			{
				array2[3] = null;
			}
			if (num >= 3)
			{
				array2[2] = string.Empty;
			}
			if (num >= 2)
			{
				array2[1] = string.Empty;
			}
			if (num >= 1)
			{
				array2[0] = string.Empty;
			}
			UserProfile userProfile2 = ProfilePropertyLoader.GetPageProfile(HttpContext.Current.Handler as Page);
			if (userProfile2 == null || !userProfile2.IsSelf)
			{
				userProfile2 = ProfileLoader.GetProfileLoader().GetUserProfile();
			}
			if (userProfile2 == null)
			{
				sPReliabilityMonitor.UnexpectedFailure(5252637u, "WopiMySiteInfoNode OnFormSave userProfile is null");
				return;
			}
			if (array2.Length >= 1)
			{
				array2[0] = SPUtility.GetLocalizedString("$Resources:spscore,OneDrivePro;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
			}
			if (array2.Length >= 2 && userProfile2.ProfileManager != null)
			{
				array2[1] = userProfile2.UserProfileManager.MySiteHostUrl;
			}
			if (array2.Length >= 3)
			{
				if (userProfile2.PersonalSite != null)
				{
					array2[2] = SPUrlUtility.CombineUrl(userProfile2.PersonalUrl.AbsoluteUri, "Documents");
					if (array2.Length == 4)
					{
						array2[3] = MySiteDocumentLibraryUtil.GetMySiteDocumentLibrary(userProfile2.PersonalSite.RootWeb, fetchMetadata: false);
					}
				}
				else
				{
					SPReliabilityMonitorBase.WriteStartTag(5252638u, "WopiMySiteInfoNode OnFormSave CreatePersonalSiteEnque is called");
					userProfile2.CreatePersonalSiteEnque(isInteractive: true);
				}
			}
			sPReliabilityMonitor.Success();
		}
		else
		{
			sPReliabilityMonitor.UnexpectedFailure(5252640u, "WopiMySiteInfoNode OnFormSave Failed: node is null.");
		}
	}
}
