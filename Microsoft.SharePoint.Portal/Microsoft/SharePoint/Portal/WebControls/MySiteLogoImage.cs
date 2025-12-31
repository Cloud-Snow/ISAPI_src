using System;
using System.ComponentModel;
using System.Drawing.Design;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MySiteLogoImage : ImageRegistration
{
	private string m_strLogoImageUrl = "";

	[Editor("System.Web.UI.Design.ImageUrlEditor, System.Web.UI.Design.dll", typeof(UITypeEditor))]
	public string LogoImageUrl
	{
		get
		{
			return m_strLogoImageUrl;
		}
		set
		{
			m_strLogoImageUrl = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			Enabled = false;
			return;
		}
		base.OnLoad(e);
		Initialize();
		EnableViewState = false;
	}

	private void Initialize()
	{
		if (!Enabled)
		{
			return;
		}
		SPWeb sPWeb = null;
		bool flag = false;
		bool flag2 = false;
		Height = Unit.Pixel(60);
		Width = Unit.Pixel(60);
		UserProfile ownerProfile = IdentityControl.GetOwnerProfile(HttpContext.Current.Handler as Page, SPControl.GetContextWeb(HttpContext.Current));
		if (ownerProfile != null)
		{
			ImageUrl = UserProfileGlobal.GetMediumThumbnailUrl((string)ownerProfile["PictureURL"].Value);
			flag = !string.IsNullOrEmpty(ImageUrl);
			AlternateText = (string)ownerProfile["PreferredName"].Value;
			flag2 = !string.IsNullOrEmpty(AlternateText);
			if (!flag || !flag2)
			{
				sPWeb = ((Context == null) ? SPControl.GetContextWeb(HttpContext.Current) : SPControl.GetContextWeb(Context));
				if (sPWeb != null)
				{
					if (!flag)
					{
						ImageUrl = sPWeb.SiteLogoUrl;
						flag = !string.IsNullOrEmpty(ImageUrl);
					}
					if (!flag2)
					{
						AlternateText = sPWeb.SiteLogoDescription;
						flag2 = !string.IsNullOrEmpty(AlternateText);
					}
				}
			}
		}
		if (!flag)
		{
			ImageUrl = LogoImageUrl;
			if (string.IsNullOrEmpty(ImageUrl))
			{
				ImageUrl = "/" + SPUtility.ContextLayoutsFolder + "/images/blank.gif";
			}
		}
		if (!flag2)
		{
			AlternateText = "";
			GenerateEmptyAlternateText = true;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (Enabled)
		{
			if (string.IsNullOrEmpty(ImageUrl))
			{
				Initialize();
			}
			MdsChromeControl.RegisterPageUpdateJson("{\r\n                    \"ImageUrl\" : \"" + ImageUrl + "\", \r\n                    \"AlternateText\" : \"" + AlternateText + "\" \r\n                }", this);
			MdsChromeControl.RegisterPageUpdateFunction("SiteLogoImagePageUpdate(ctrl, data);", this);
			base.OnPreRender(e);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (Enabled)
		{
			if (string.IsNullOrEmpty(ImageUrl))
			{
				Initialize();
			}
			base.Render(output);
		}
	}
}
