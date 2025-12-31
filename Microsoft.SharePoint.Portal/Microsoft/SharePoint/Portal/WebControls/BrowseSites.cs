using System;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:browsesites")]
public class BrowseSites : CacheableWebPart
{
	private SPWeb web;

	private SPList thislist;

	private SPFieldCollection fields;

	protected bool m_fBulleted;

	protected bool m_fHorizontalAlign;

	[DefaultValue(false)]
	[Resources("BrowseSitesWebpart_Property_ShowBullets_Text", "", "BrowseSitesWebpart_Property_ShowBullets_Description")]
	[WebPartStorage(Storage.Shared)]
	public bool ShowBullets
	{
		get
		{
			return m_fBulleted;
		}
		set
		{
			m_fBulleted = value;
		}
	}

	[DefaultValue(false)]
	[Resources("BrowseSitesWebpart_Property_ShowHorizontal_Text", "", "BrowseSitesWebpart_Property_ShowHorizontal_Description")]
	[WebPartStorage(Storage.Shared)]
	public bool ShowGroupsHorizontal
	{
		get
		{
			return m_fHorizontalAlign;
		}
		set
		{
			m_fHorizontalAlign = value;
		}
	}

	public BrowseSites()
	{
	}

	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected override void OnLoad(object sender, EventArgs e)
	{
		if (base.UnderPortalSite)
		{
			ChromeType = PartChromeType.None;
			base.UseDefaultStyles = false;
			base.CacheTimeout = 600;
		}
	}

	/// <param name="HtwWriter"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter HtwWriter)
	{
		if (!base.UnderPortalSite)
		{
			RenderOutOfContextMode(HtwWriter);
			return;
		}
		bool flag = false;
		if (!SiteInfo.HasPermissions(SPRights.ManageWeb))
		{
			flag = true;
			if (RenderCachedOutput(ref HtwWriter))
			{
				return;
			}
		}
		web = SPControl.GetContextWeb(Context);
		string url = web.Url;
		int num = 0;
		int num2 = 0;
		int num3 = 0;
		int num4 = 0;
		bool flag2 = false;
		thislist = SiteRegCatPicker.GetList(Page.Request);
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Width, "100%");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Cellpadding, "2");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Cellspacing, "0");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-toc");
		HtwWriter.RenderBeginTag(HtmlTextWriterTag.Table);
		HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Colspan, "2");
		HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-portaltitle");
		HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
		HtwWriter.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.SiteRegistry_BrowseSitesBy_WebPart_Title)));
		HtwWriter.RenderEndTag();
		HtwWriter.RenderEndTag();
		if (thislist != null)
		{
			if (((int)thislist.BaseTemplate).Equals(300))
			{
				SPView defaultView = thislist.DefaultView;
				Guid iD = defaultView.ID;
				string text = url + "/" + defaultView.Url;
				text = text + "?View=" + SPHttpUtility.UrlKeyValueEncode("{" + iD.ToString().ToUpperInvariant() + "}");
				fields = thislist.Fields;
				HtwWriter.AddAttribute(HtmlTextWriterAttribute.Valign, "top");
				HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
				if (m_fHorizontalAlign)
				{
					foreach (SPField field in fields)
					{
						if ((field.Type.Equals(SPFieldType.Choice) || field.Type.Equals(SPFieldType.MultiChoice)) && field.Filterable)
						{
							num2 = checked(num2 + 1);
						}
					}
					num3 = num2 / 2;
				}
				checked
				{
					foreach (SPField field2 in fields)
					{
						if ((!field2.Type.Equals(SPFieldType.Choice) && !field2.Type.Equals(SPFieldType.MultiChoice)) || !field2.Filterable)
						{
							continue;
						}
						string title;
						string internalName;
						StringCollection choices;
						if (field2.Type.Equals(SPFieldType.Choice))
						{
							SPFieldChoice sPFieldChoice = (SPFieldChoice)field2;
							title = sPFieldChoice.Title;
							internalName = sPFieldChoice.InternalName;
							choices = sPFieldChoice.Choices;
						}
						else
						{
							SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)field2;
							title = sPFieldMultiChoice.Title;
							internalName = sPFieldMultiChoice.InternalName;
							choices = sPFieldMultiChoice.Choices;
						}
						if (num == 2)
						{
							HtwWriter.RenderEndTag();
							HtwWriter.AddAttribute(HtmlTextWriterAttribute.Valign, "top");
							HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
							num = 0;
						}
						if (!m_fHorizontalAlign)
						{
							HtwWriter.AddAttribute(HtmlTextWriterAttribute.Width, "50%");
							HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
						}
						else if (num4 == 0)
						{
							HtwWriter.AddAttribute(HtmlTextWriterAttribute.Width, "50%");
							HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
						}
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-toccat");
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Div);
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Cellpadding, "0");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Cellspacing, "0");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Border, "0");
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Table);
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-catindent");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Align, SiteInfo.GetLeftAlignValue());
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
						HtwWriter.RenderEndTag();
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-smallheader");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Align, SiteInfo.GetLeftAlignValue());
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Width, "100%");
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
						HtwWriter.Write(SPHttpUtility.HtmlEncode(title));
						HtwWriter.RenderEndTag();
						HtwWriter.RenderEndTag();
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-catsectionline");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Colspan, "2");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Width, "100%");
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
						HtwWriter.RenderEndTag();
						HtwWriter.RenderEndTag();
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-catindent");
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
						HtwWriter.RenderEndTag();
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-vb");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Valign, "top");
						HtwWriter.AddAttribute(HtmlTextWriterAttribute.Align, SiteInfo.GetLeftAlignValue());
						HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
						if (!m_fBulleted)
						{
							HtwWriter.RenderBeginTag(HtmlTextWriterTag.Span);
							int num5 = 0;
							StringEnumerator enumerator3 = choices.GetEnumerator();
							try
							{
								while (enumerator3.MoveNext())
								{
									string current = enumerator3.Current;
									string text2 = current.Trim();
									string urlAttributeToEncode = text + "&" + SPHttpUtility.UrlKeyValueEncode("FilterField1") + "=" + SPHttpUtility.UrlKeyValueEncode(internalName) + "&" + SPHttpUtility.UrlKeyValueEncode("FilterValue1") + "=" + SPHttpUtility.UrlKeyValueEncode(text2);
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Href, SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode));
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Title, HttpEncodingUtility.HtmlAttributeEncode(text2));
									HtwWriter.RenderBeginTag(HtmlTextWriterTag.A);
									HtwWriter.Write(SPHttpUtility.HtmlEncode(text2));
									HtwWriter.RenderEndTag();
									num5++;
									if (num5 < choices.Count)
									{
										HtwWriter.Write(" | ");
									}
								}
							}
							finally
							{
								if (enumerator3 is IDisposable disposable)
								{
									disposable.Dispose();
								}
							}
							HtwWriter.RenderEndTag();
						}
						else
						{
							HtwWriter.RenderBeginTag(HtmlTextWriterTag.Table);
							StringEnumerator enumerator4 = choices.GetEnumerator();
							try
							{
								while (enumerator4.MoveNext())
								{
									string current2 = enumerator4.Current;
									HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Valign, "top");
									HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Src, ResourceFilePath.SharedImageUrl("lstbulet.gif"));
									HtwWriter.RenderBeginTag(HtmlTextWriterTag.Img);
									HtwWriter.RenderEndTag();
									HtwWriter.RenderEndTag();
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-vb ms-lsmin");
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Valign, "top");
									HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
									string urlAttributeToEncode = text + "&" + SPHttpUtility.UrlKeyValueEncode("FilterField1") + "=" + SPHttpUtility.UrlKeyValueEncode(internalName) + "&" + SPHttpUtility.UrlKeyValueEncode("FilterValue1") + "=" + SPHttpUtility.UrlKeyValueEncode(current2);
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Href, SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode));
									HtwWriter.AddAttribute(HtmlTextWriterAttribute.Title, HttpEncodingUtility.HtmlAttributeEncode(current2));
									HtwWriter.RenderBeginTag(HtmlTextWriterTag.A);
									HtwWriter.Write(SPHttpUtility.HtmlEncode(current2));
									HtwWriter.RenderEndTag();
									HtwWriter.RenderEndTag();
									HtwWriter.RenderEndTag();
								}
							}
							finally
							{
								if (enumerator4 is IDisposable disposable2)
								{
									disposable2.Dispose();
								}
							}
							HtwWriter.RenderEndTag();
						}
						HtwWriter.RenderEndTag();
						HtwWriter.RenderEndTag();
						HtwWriter.RenderEndTag();
						HtwWriter.RenderEndTag();
						if (!m_fHorizontalAlign)
						{
							HtwWriter.RenderEndTag();
							num++;
							continue;
						}
						num4++;
						if (num4 == num3)
						{
							HtwWriter.RenderEndTag();
							num4 = 0;
							num++;
						}
					}
					HtwWriter.RenderEndTag();
					HtwWriter.RenderEndTag();
				}
			}
			else
			{
				flag2 = true;
			}
		}
		else
		{
			flag2 = true;
		}
		if (flag2)
		{
			HtwWriter.RenderBeginTag(HtmlTextWriterTag.Tr);
			HtwWriter.AddAttribute(HtmlTextWriterAttribute.Class, "ms-descriptiontext ms-catdesctext");
			HtwWriter.RenderBeginTag(HtmlTextWriterTag.Td);
			HtwWriter.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.SiteRegistry_Views_NotValid_Text)));
			HtwWriter.RenderEndTag();
			HtwWriter.RenderEndTag();
			HtwWriter.RenderEndTag();
		}
		if (flag)
		{
			StoreCachedOutput(ref HtwWriter);
		}
	}
}
