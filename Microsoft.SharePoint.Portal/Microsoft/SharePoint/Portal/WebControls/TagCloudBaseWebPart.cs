using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:TagCloudBaseWebPart")]
public abstract class TagCloudBaseWebPart : WebPartLoc
{
	private bool m_fShowCount;

	private long m_nItemMinCount;

	private long m_nItemMaxCount;

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("TagCloudWebPart_Property_ShowCount_Text", "TagCloudWebPart_ToolPart_Group", "TagCloudWebPart_Property_ShowCount_Description")]
	[WebBrowsable(true)]
	public bool ShowCount
	{
		get
		{
			return m_fShowCount;
		}
		set
		{
			m_fShowCount = value;
		}
	}

	private long ItemMinCount
	{
		get
		{
			return m_nItemMinCount;
		}
		set
		{
			m_nItemMinCount = value;
		}
	}

	private long ItemMaxCount
	{
		get
		{
			return m_nItemMaxCount;
		}
		set
		{
			m_nItemMaxCount = value;
		}
	}

	protected override string DesignTimeHtml
	{
		get
		{
			List<string> list = new List<string>();
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item1));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item2));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item3));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item4));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item5));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item6));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item7));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item8));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item9));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item10));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item11));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item12));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item13));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item14));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item15));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item16));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item17));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item18));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item19));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item20));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item21));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item22));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item23));
			list.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_Preview_Item24));
			list.Sort();
			List<TagCloudItem> list2 = new List<TagCloudItem>();
			long num = 1L;
			long num2 = 1L;
			foreach (string item in list)
			{
				list2.Add(new TagCloudItem(item, num, null));
				num = checked(num + num2);
				if (checked(num - 1) % 5 == 0)
				{
					num2 = checked(num2 * -1);
				}
			}
			StringBuilder stringBuilder = new StringBuilder(1024);
			StringWriter writer = new StringWriter(stringBuilder, CultureInfo.CurrentCulture);
			HtmlTextWriter htw = new HtmlTextWriter(writer);
			GetHtml(htw, list2.ToArray());
			return stringBuilder.ToString();
		}
	}

	public TagCloudBaseWebPart()
	{
		ShowCount = false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		CssRegistration.Register("Themable/portal.css");
		base.OnPreRender(e);
	}

	private void ComputeItemCountLimits(TagCloudItem[] items)
	{
		if (items == null || items.Length == 0)
		{
			ItemMaxCount = 0L;
			ItemMinCount = 0L;
			return;
		}
		long num = long.MinValue;
		long num2 = long.MaxValue;
		foreach (TagCloudItem tagCloudItem in items)
		{
			if (tagCloudItem.Count > num)
			{
				num = tagCloudItem.Count;
			}
			if (tagCloudItem.Count < num2)
			{
				num2 = tagCloudItem.Count;
			}
		}
		ItemMaxCount = num;
		ItemMinCount = num2;
	}

	private uint GetItemRank(TagCloudItem item, uint nMaxRank)
	{
		float num = ItemMaxCount;
		float num2 = ItemMinCount;
		checked
		{
			if (num2 == num)
			{
				return 1 + unchecked(nMaxRank / 2);
			}
			uint num3 = 1 + (uint)((float)(nMaxRank - 1) * ((float)item.Count - num2) / (num - num2));
			if (SocialDataGlobal.IsQuickTag(item.Name) && num3 > 1 + unchecked(nMaxRank / 2))
			{
				num3 = 1 + unchecked(nMaxRank / 2);
			}
			return num3;
		}
	}

	private void RenderItem(HtmlTextWriter htw, TagCloudItem item)
	{
		if (string.IsNullOrEmpty(item.Link))
		{
			htw.Write("<span class=\"rank" + GetItemRank(item, 9u).ToString(CultureInfo.InvariantCulture) + "\" >");
		}
		else
		{
			htw.Write("<a class=\"rank" + GetItemRank(item, 9u).ToString(CultureInfo.InvariantCulture) + "\" href=\"" + SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(item.Link)) + "\">");
		}
		htw.Write(SPHttpUtility.HtmlEncode(item.Name));
		if (ShowCount)
		{
			htw.Write(SPHttpUtility.HtmlEncode("(" + item.Count.ToString(CultureInfo.CurrentCulture) + ")"));
		}
		if (string.IsNullOrEmpty(item.Link))
		{
			htw.Write("</span>");
		}
		else
		{
			htw.Write("</a>");
		}
	}

	protected void GetHtml(HtmlTextWriter htw, TagCloudItem[] items)
	{
		if (items == null || items.Length <= 0)
		{
			return;
		}
		ComputeItemCountLimits(items);
		if (string.IsNullOrEmpty(base.Width))
		{
			htw.Write("<div id=\"tagCloudData" + ClientID + "\" class=\"ms-TagCloud ms-TagCloudLink\">");
		}
		else
		{
			htw.Write("<div id=\"tagCloudData" + ClientID + "\" class=\"ms-TagCloud ms-TagCloudLink\" style=\"width:" + base.Width + ";\">");
		}
		checked
		{
			for (int i = 0; i < items.Length; i++)
			{
				RenderItem(htw, items[i]);
				if (i < items.Length - 1)
				{
					htw.Write("<span class=\"spacer\"> </span>");
				}
			}
			htw.Write("</div>");
		}
	}
}
