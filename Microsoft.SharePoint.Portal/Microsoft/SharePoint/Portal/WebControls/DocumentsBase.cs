using System;
using System.Collections;
using System.Security.Permissions;
using System.Text;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class DocumentsBase : QueryResultBase
{
	protected string m_strMoreUrl;

	protected UserProfile m_objProfile;

	protected Hashtable m_htDocItems;

	protected string UserAccountName
	{
		get
		{
			EnsureUserProfile();
			if (m_objProfile == null)
			{
				return string.Empty;
			}
			return (string)m_objProfile["AccountName"].Value;
		}
	}

	protected string UserPreferredName
	{
		get
		{
			EnsureUserProfile();
			if (m_objProfile == null)
			{
				return string.Empty;
			}
			return (string)m_objProfile["PreferredName"].Value;
		}
	}

	public DocumentsBase()
	{
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		base.RemoveDuplicateUrls = true;
		base.DesignTimeUseNoResults = false;
		base.HasOwnQueryContext = true;
		base.SupportSortBy = false;
		SupportRowSeparator = false;
		RowNumberForEachItem = 1;
		base.OpenNewWindowForMatchingItems = false;
		base.SpacingStyleSheetID = 43;
		base.LocIdForNoResults = LocStringId.MyPage_NoDocumentsMessage_Text;
		base.ShouldEncodeUrlBasePath = true;
		base.FixLayout = true;
		base.OnInit(sender, e);
	}

	internal override string RealizeQueryString(string strQuery)
	{
		if (!UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			return string.Empty;
		}
		if (UserPreferredName.Length == 0)
		{
			return string.Empty;
		}
		m_strMoreUrl = ResourceFilePath.LayoutsPageUrlWithSubWeb("MyDocuments.aspx") + "?accountname=" + SPHttpUtility.UrlKeyValueEncode(UserAccountName);
		TitleUrl = m_strMoreUrl;
		StringBuilder stringBuilder = new StringBuilder("", 256);
		string value = UserPreferredName.Replace("'", "''");
		string value2 = UserAccountName.Replace("'", "''");
		stringBuilder.Append("SELECT path, doctitle, write, contentclass, sitename ");
		stringBuilder.Append("FROM scope() WHERE ");
		stringBuilder.Append("(docauthor = '");
		stringBuilder.Append(value);
		stringBuilder.Append("' OR docauthor = '");
		stringBuilder.Append(value2);
		stringBuilder.Append("')");
		stringBuilder.Append(" AND ");
		stringBuilder.Append("isdocument");
		stringBuilder.Append(" = 1");
		stringBuilder.Append(" order by write desc");
		return stringBuilder.ToString();
	}

	private void EnsureUserProfile()
	{
		if (m_objProfile != null)
		{
			return;
		}
		try
		{
			UserProfile userProfile = null;
			if (Page is IPersonalPage)
			{
				if (!((IPersonalPage)Page).IsPersonal)
				{
					if (((IPersonalPage)Page).IsProfileError)
					{
						Visible = false;
					}
					else
					{
						userProfile = ((IPersonalPage)Page).Profile;
					}
				}
				else
				{
					userProfile = ((IPersonalPage)Page).MyProfile;
				}
			}
			else
			{
				userProfile = PersonalSpaceGlobal2.GetUserProfileNotPersonalPage(Page);
			}
			if (userProfile != null)
			{
				m_objProfile = userProfile;
			}
		}
		catch (UserProfileException ex)
		{
			ULS.SendTraceTag(929593721u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "My Site Documents Web Part: Error loading user profile for web part: {0}.", ex);
			Visible = false;
		}
	}
}
