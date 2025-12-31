using System;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.MobileControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.MobileControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

public abstract class MossWebPartMobileAdapterBase : WebPartMobileAdapter
{
	private string m_moreText = SPResource.GetString("HelpUIMoreItems");

	private IMobileControlCreator m_controlCreator;

	private IProfileManipulator m_profileManipulator;

	private UserProfile m_profile;

	private int m_itemCount;

	private int m_itemCountForSummaryView = 3;

	internal IMobileControlCreator ControlCreator
	{
		get
		{
			IMobileControlCreator obj = m_controlCreator ?? new MobileControlCreator();
			IMobileControlCreator result = obj;
			m_controlCreator = obj;
			return result;
		}
	}

	internal IProfileManipulator ProfileManipulator
	{
		get
		{
			IProfileManipulator obj = m_profileManipulator ?? new ProfileManipulator(base.Page);
			IProfileManipulator result = obj;
			m_profileManipulator = obj;
			return result;
		}
	}

	protected virtual UserProfile Profile
	{
		get
		{
			if (m_profile == null)
			{
				ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(base.MobilePage);
				m_profile = profilePropertyLoader.ProfileLoaded;
			}
			return m_profile;
		}
	}

	protected virtual int ItemCount
	{
		get
		{
			return m_itemCount;
		}
		set
		{
			m_itemCount = value;
		}
	}

	protected virtual int ItemCountForSummaryView
	{
		get
		{
			return m_itemCountForSummaryView;
		}
		set
		{
			m_itemCountForSummaryView = value;
		}
	}

	protected override string DetailViewPageUrl
	{
		get
		{
			string text = base.DetailViewPageUrl;
			if (ProfileManipulator.ProfilePropertyLoader != null && !ProfileManipulator.IsProfileOwner)
			{
				string profileValue = ProfileManipulator.GetProfileValue("AccountName");
				text = text + "&accountname=" + SPHttpUtility.UrlKeyValueEncode(profileValue);
			}
			return text;
		}
	}

	protected virtual void CreateControlsForWebPartHeader(WebPartIconLink iconLink)
	{
		System.Web.UI.MobileControls.Image image = CreateWebPartIcon(iconLink);
		image.BreakAfter = false;
		LiteralText child = ControlCreator.CreateLiteralTextControl(" ", breakAfter: false);
		System.Web.UI.MobileControls.Label label = CreateMossWebPartLabel();
		if (label != null)
		{
			label.BreakAfter = false;
			string text = Convert.ToString(ItemCount, CultureInfo.InvariantCulture);
			string format = " " + WCUtil.Text(htmlEncode: false, LocStringId.MobileSharingCenter_Count_Text);
			text = string.Format(CultureInfo.InvariantCulture, format, new object[1] { text });
			System.Web.UI.MobileControls.Label label2 = ControlCreator.CreateLabelControl(text, bold: true, breakAfter: true);
			label2.StyleReference = "MobileItemCountLabelStyle";
			base.Controls.Add(image);
			base.Controls.Add(child);
			base.Controls.Add(label);
			base.Controls.Add(label2);
		}
	}

	protected System.Web.UI.MobileControls.Image CreateBirthDayItemBulletControl()
	{
		return ControlCreator.CreateImageControl(ResourceFilePath.SharedImageUrl("coll_anniv.png"), breakAfter: false);
	}

	protected System.Web.UI.MobileControls.Image CreateItemBulletControl()
	{
		return ControlCreator.CreateImageControl(ItemBulletIconUrl, breakAfter: false);
	}

	protected virtual Link CreateMoreLinkControl()
	{
		System.Web.UI.MobileControls.Image image = CreateWebPartIcon(WebPartIconLink.LinkToDetailView);
		Link link = new Link();
		link.Text = m_moreText;
		link.NavigateUrl = image.NavigateUrl;
		return link;
	}

	protected virtual System.Web.UI.MobileControls.Label CreateMossWebPartLabel()
	{
		return CreateWebPartLabel();
	}

	protected virtual void CreateControlsForWebPartHeaderAdv(WebPartIconLink iconLink)
	{
		System.Web.UI.WebControls.Label label = CreateMossWebPartLabelAdv();
		if (label != null)
		{
			string text = Convert.ToString(ItemCount, CultureInfo.InvariantCulture);
			string format = " " + WCUtil.Text(htmlEncode: false, LocStringId.MobileSharingCenter_Count_Text);
			text = string.Format(CultureInfo.InvariantCulture, format, new object[1] { text });
			System.Web.UI.WebControls.Label child = CreateLabelControlAdv(text);
			base.Controls.Add(label);
			base.Controls.Add(child);
			base.Controls.Add(new LiteralControl("<br/>"));
		}
	}

	protected virtual System.Web.UI.WebControls.Label CreateMossWebPartLabelAdv()
	{
		return CreateWebPartLabelAdv();
	}

	protected virtual System.Web.UI.WebControls.Label CreateLabelControlAdv(string text)
	{
		System.Web.UI.WebControls.Label label = new System.Web.UI.WebControls.Label();
		label.Text = MobileUtility.RemoveNewlines(text);
		label.CssClass = "mb-wp-title-text";
		return label;
	}

	protected Literal CreateLiteralTextControlAdv(string text)
	{
		Literal literal = new Literal();
		literal.Text = text;
		return literal;
	}

	protected System.Web.UI.WebControls.Image CreateItemBulletControlAdv()
	{
		System.Web.UI.WebControls.Image image = new System.Web.UI.WebControls.Image();
		image.ImageUrl = ItemBulletIconUrl;
		return image;
	}

	protected virtual HyperLink CreateMoreLinkControlAdv()
	{
		System.Web.UI.WebControls.Image image = CreateWebPartIconAdv(WebPartIconLink.LinkToDetailView);
		HyperLink hyperLink = new HyperLink();
		hyperLink.Text = m_moreText;
		hyperLink.NavigateUrl = image.ImageUrl;
		hyperLink.CssClass = "mb-wp-more-link";
		return hyperLink;
	}

	protected MossWebPartMobileAdapterBase()
	{
	}
}
