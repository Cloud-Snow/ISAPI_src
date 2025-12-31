using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class AskMeAboutWebPart : WebPartLoc, IDesignTimeHtmlProvider
{
	private const int numDefaultDisplayCount = 15;

	private const int maxNumberOfCharacters = 650;

	private UserProfileValueCollection m_propertyCollection;

	private UserProfile m_OwnerProfile;

	private bool m_fShowEmptyText;

	private string strEllipsis = StringResourceManager.GetString(LocStringId.MyDocuments_Ellipses_Text);

	private ProfilePropertyValue m_aboutMeValue;

	private EditProfileButton m_editButton;

	private FollowOrStopFollowingButton m_followButton;

	private ProfileDetailsViewer m_profileDetailsViewer;

	private int m_CompatibilityLevel = 14;

	private int m_maxCharactersInPropertyName = 20;

	private int CompatibilityLevel
	{
		get
		{
			return m_CompatibilityLevel;
		}
		set
		{
			m_CompatibilityLevel = value;
		}
	}

	[DefaultValue(20)]
	[Resources("AskMeAbout_MaxCharsInSkill_Text", "Webpart__Custome_Property_Text", "AskMeAbout_MaxCharsInSkill_Text")]
	[WebPartStorage(Storage.Shared)]
	public int MaxCharactersInPropertyName
	{
		get
		{
			return m_maxCharactersInPropertyName;
		}
		set
		{
			m_maxCharactersInPropertyName = ((value > strEllipsis.Length) ? value : checked(strEllipsis.Length + 1));
		}
	}

	public bool ShowAllKeywords
	{
		get
		{
			if (!base.DesignMode)
			{
				string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ShowAllKeywords");
				if (!string.IsNullOrEmpty(value) && value.Equals("1", StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
			}
			return false;
		}
	}

	internal bool ShowTitle { get; set; }

	internal bool ShowAboutMeOnly { get; set; }

	private UserProfile OwnerProfile
	{
		get
		{
			if (m_OwnerProfile == null)
			{
				if (Page is IPersonalPage)
				{
					m_OwnerProfile = (Page as IPersonalPage).Profile;
				}
				else
				{
					ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
					if (profilePropertyLoader != null)
					{
						m_OwnerProfile = profilePropertyLoader.ProfileLoaded;
					}
					else
					{
						m_OwnerProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
					}
				}
			}
			return m_OwnerProfile;
		}
	}

	public AskMeAboutWebPart()
	{
	}

	public override ToolPart[] GetToolParts()
	{
		return new ToolPart[2]
		{
			new CustomPropertyToolPart(),
			new WebPartToolPart()
		};
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		if (OwnerProfile != null)
		{
			m_propertyCollection = OwnerProfile["SPS-Responsibility"];
			RenderWebPart(htmlTextWriter);
			htmlTextWriter.Close();
		}
		return stringWriter.ToString();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	protected override void CreateChildControls()
	{
		if (CompatibilityLevel >= 15)
		{
			m_aboutMeValue = new ProfilePropertyValue();
			m_aboutMeValue.PropertyName = "AboutMe";
			m_aboutMeValue.PrefixBrIfNotEmpty = false;
			Controls.Add(m_aboutMeValue);
			m_editButton = new EditProfileButton();
			m_editButton.ID = "ddlEditProfile";
			m_editButton.Page = Page;
			Controls.Add(m_editButton);
			m_followButton = new FollowOrStopFollowingButton();
			m_followButton.ID = "TBBAddtoColleagues";
			m_followButton.CssClass = "ms-my-addcolleague";
			m_followButton.Page = Page;
			Controls.Add(m_followButton);
			m_profileDetailsViewer = new ProfileDetailsViewer();
			m_profileDetailsViewer.ID = "ProfileDetailsViewer";
			m_profileDetailsViewer.Collapsible = true;
			m_profileDetailsViewer.Collapsed = true;
			m_profileDetailsViewer.UseMoreInformationStringForExpandButton = true;
			Controls.Add(m_profileDetailsViewer);
		}
		base.CreateChildControls();
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		SPSite site = SPContext.Current.Site;
		if (site != null)
		{
			CompatibilityLevel = site.CompatibilityLevel;
		}
		ScriptLink.RegisterOnDemand(Page, "portal.js", localizable: false);
		CssRegistration.Register("Themable/portal.css");
		base.OnInit(sender, e);
	}

	protected override void OnPreRender(object sender, EventArgs e)
	{
		if (OwnerProfile == null)
		{
			Hidden = true;
		}
		else
		{
			m_propertyCollection = OwnerProfile["SPS-Responsibility"];
			Privacy effectivePrivacy = MySitePublicWebPartPage.GetEffectivePrivacy(Page);
			if (!OwnerProfile["SPS-Responsibility"].PrivacyCheck(effectivePrivacy) || m_propertyCollection == null || m_propertyCollection.Count == 0)
			{
				m_fShowEmptyText = true;
			}
			if (m_propertyCollection.ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
			{
				ProfilePropertyLoader.FindLoader(Page)?.AddTaxonomyTermsToFetch(m_propertyCollection);
			}
		}
		if (CompatibilityLevel >= 15 && !ShowTitle)
		{
			ChromeType = PartChromeType.None;
			WebPartTitleTranslator.TranslateTitle(this);
		}
		OnPreRender(e);
	}

	private void RenderValues(HtmlTextWriter writer, int startIndex, int endIndex)
	{
		int num = startIndex;
		checked
		{
			if (CompatibilityLevel < 15)
			{
				string text = null;
				if (OwnerProfile["WorkEmail"].Value != null)
				{
					text = OwnerProfile["WorkEmail"].Value.ToString();
				}
				string[] array = null;
				if (m_propertyCollection.ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
				{
					ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
					if (profilePropertyLoader != null)
					{
						array = profilePropertyLoader.GetTaxonomyTermValues(m_propertyCollection);
					}
				}
				if (array == null)
				{
					array = ProfilePropertyLoader.GetValueCollectionStringRepresentation(m_propertyCollection);
				}
				if (array == null)
				{
					return;
				}
				if (array.Length - 1 < num)
				{
					num = array.Length - 1;
				}
				while (num >= endIndex)
				{
					string text2 = array[num];
					if (!string.IsNullOrEmpty(text2))
					{
						string format = StringResourceManager.GetString(LocStringId.AskMeAbout_PrepopulateQuestion_Text);
						format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text2 });
						writer.Write("<span>");
						writer.Write("<img src=\"/_layouts/IMAGES/hBulletLN.gif\" />");
						writer.Write("<a style=\"padding-left:5px;\" href=\"javascript:SP.SOD.executeFunc('portal.js', 'NavigateToNoteboard', function () {NavigateToNoteboard('" + SPHttpUtility.EcmaScriptStringLiteralEncode(format) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(format)) + "', " + ((text != null) ? ("'" + SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.UrlPathEncode(text)) + "'") : "null") + ");})\" title=\"" + SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(text2) + "\">");
						if (text2.Length > MaxCharactersInPropertyName)
						{
							string valueToEncode = text2.Substring(0, MaxCharactersInPropertyName - strEllipsis.Length) + strEllipsis;
							writer.Write(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode));
						}
						else
						{
							writer.Write(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(text2));
						}
						writer.Write("</a>");
						writer.Write("</span>");
						num--;
					}
				}
				return;
			}
			string atMentionUrl = GetAtMentionUrl();
			Term[] array2 = null;
			if (m_propertyCollection.ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
			{
				ProfilePropertyLoader profilePropertyLoader2 = ProfilePropertyLoader.FindLoader(Page);
				if (profilePropertyLoader2 != null)
				{
					array2 = profilePropertyLoader2.GetTaxonomyTerms(m_propertyCollection);
				}
			}
			if (array2 == null)
			{
				return;
			}
			while (num >= endIndex)
			{
				Term term = null;
				string value = string.Empty;
				if (array2.Length >= num)
				{
					term = array2[num];
					value = term.Name;
				}
				if (term != null && !string.IsNullOrEmpty(value))
				{
					writer.Write("<span class=\"ms-textSmall\">");
					writer.Write("<span class=\"ms-askMeAbout-bulletImage\"></span>");
					writer.Write(GetValueLink(term, atMentionUrl, num, fTrimName: true));
					writer.Write("</span>");
					num--;
				}
			}
		}
	}

	private string GetHeadingText(int valueCount, Term[] taxonomyTerms)
	{
		string atMentionUrl = GetAtMentionUrl();
		string text = "<a href=\"" + atMentionUrl + "\" class=\"ms-link\" id=\"atMentionLink_" + ClientID + "\">" + StringResourceManager.GetString(LocStringId.AskMeAbout_Heading_AtMention_Text) + "</a>";
		if (valueCount <= 5)
		{
			string empty = string.Empty;
			if (valueCount == 1 && taxonomyTerms.Length >= 1)
			{
				empty = StringResourceManager.GetString(Microsoft.Office.Server.Social.YammerSwitch.IsEnabled ? LocStringId.AskMeAbout_Yammer_Heading_OneTopic_Text : LocStringId.AskMeAbout_Heading_OneTopic_Text);
				empty = string.Format(CultureInfo.CurrentCulture, empty, new object[2]
				{
					text,
					GetValueLink(taxonomyTerms[0], atMentionUrl, 0)
				});
			}
			else if (valueCount == 2 && taxonomyTerms.Length >= 2)
			{
				empty = StringResourceManager.GetString(Microsoft.Office.Server.Social.YammerSwitch.IsEnabled ? LocStringId.AskMeAbout_Yammer_Heading_TwoTopics_Text : LocStringId.AskMeAbout_Heading_TwoTopics_Text);
				empty = string.Format(CultureInfo.CurrentCulture, empty, new object[3]
				{
					text,
					GetValueLink(taxonomyTerms[0], atMentionUrl, 0),
					GetValueLink(taxonomyTerms[1], atMentionUrl, 1)
				});
			}
			else if (valueCount == 3 && taxonomyTerms.Length >= 3)
			{
				empty = StringResourceManager.GetString(Microsoft.Office.Server.Social.YammerSwitch.IsEnabled ? LocStringId.AskMeAbout_Yammer_Heading_ThreeTopics_Text : LocStringId.AskMeAbout_Heading_ThreeTopics_Text);
				empty = string.Format(CultureInfo.CurrentCulture, empty, text, GetValueLink(taxonomyTerms[0], atMentionUrl, 0), GetValueLink(taxonomyTerms[1], atMentionUrl, 1), GetValueLink(taxonomyTerms[2], atMentionUrl, 2));
			}
			else if (valueCount == 4 && taxonomyTerms.Length >= 4)
			{
				empty = StringResourceManager.GetString(Microsoft.Office.Server.Social.YammerSwitch.IsEnabled ? LocStringId.AskMeAbout_Yammer_Heading_ThreeTopics_Text : LocStringId.AskMeAbout_Heading_FourTopics_Text);
				empty = string.Format(CultureInfo.CurrentCulture, empty, text, GetValueLink(taxonomyTerms[0], atMentionUrl, 0), GetValueLink(taxonomyTerms[1], atMentionUrl, 1), GetValueLink(taxonomyTerms[2], atMentionUrl, 2), GetValueLink(taxonomyTerms[3], atMentionUrl, 3));
			}
			else if (valueCount == 5 && taxonomyTerms.Length >= 5)
			{
				empty = StringResourceManager.GetString(Microsoft.Office.Server.Social.YammerSwitch.IsEnabled ? LocStringId.AskMeAbout_Yammer_Heading_FiveTopics_Text : LocStringId.AskMeAbout_Heading_FiveTopics_Text);
				empty = string.Format(CultureInfo.CurrentCulture, empty, text, GetValueLink(taxonomyTerms[0], atMentionUrl, 0), GetValueLink(taxonomyTerms[1], atMentionUrl, 1), GetValueLink(taxonomyTerms[2], atMentionUrl, 2), GetValueLink(taxonomyTerms[3], atMentionUrl, 3), GetValueLink(taxonomyTerms[4], atMentionUrl, 4));
			}
			else
			{
				if (Microsoft.Office.Server.Social.YammerSwitch.IsEnabled)
				{
					return string.Empty;
				}
				empty = StringResourceManager.GetString(LocStringId.AskMeAbout_Heading_NoTopics_Text);
				empty = string.Format(CultureInfo.CurrentCulture, empty, new object[1] { text });
			}
			return "<div class=\"ms-askMeAbout-valuesFiveOrLess\">" + empty + "</div>";
		}
		string format = StringResourceManager.GetString(Microsoft.Office.Server.Social.YammerSwitch.IsEnabled ? LocStringId.AskMeAbout_Yammer_Heading_MoreThanFiveTopics_Text : LocStringId.AskMeAbout_Heading_MoreThanFiveTopics_Text);
		format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { text });
		return "<div class=\"ms-askMeAbout-valuesMoreThanFive\">" + format + "</div>";
	}

	private string GetAtMentionUrl()
	{
		UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
		Guid rawPartitionID = UserProfileApplicationProxy.GetRawPartitionID(SPServiceContext.Current);
		string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, rawPartitionID);
		string text = UrlUtility.EnsureTrailingSlash(mySitePortalUrl) + "default.aspx";
		text = text + "?" + SPHttpUtility.UrlKeyValueEncode("MentionPerson", OwnerProfile.AccountName);
		return text + "&" + SPHttpUtility.UrlKeyValueEncode("MentionPersonName", OwnerProfile.DisplayName);
	}

	private string GetValueLink(Term term, string atMentionUrl, int valueIndex, bool fTrimName = false)
	{
		string text = null;
		if (OwnerProfile["WorkEmail"].Value != null)
		{
			text = OwnerProfile["WorkEmail"].Value.ToString();
		}
		string text2 = "aboutMeLink_" + ClientID + "_" + valueIndex.ToString(CultureInfo.InvariantCulture);
		string valueToEncode = term.Id.ToString("D");
		string name = term.Name;
		string valueToEncode2 = name;
		if (fTrimName && name.Length > MaxCharactersInPropertyName)
		{
			valueToEncode2 = name.Substring(0, checked(MaxCharactersInPropertyName - strEllipsis.Length)) + strEllipsis;
		}
		valueToEncode2 = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode2);
		IPersonalPage personalPage = Page as IPersonalPage;
		SPSite sPSite = null;
		try
		{
			if (personalPage == null)
			{
				UserProfile userProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
				sPSite = userProfile.PersonalSite;
			}
			else
			{
				sPSite = personalPage.PersonalSite;
			}
			if (sPSite != null && !Microsoft.Office.Server.Social.YammerSwitch.IsEnabled)
			{
				string text3 = atMentionUrl + "&" + SPHttpUtility.UrlKeyValueEncode("TagID", valueToEncode) + "&" + SPHttpUtility.UrlKeyValueEncode("TagText", name);
				return "<a href=\"" + text3 + "\" id=\"" + text2 + "\">" + valueToEncode2 + "</a>";
			}
			if (text != null)
			{
				string format = StringResourceManager.GetString(LocStringId.AskMeAbout_PrepopulateQuestion_Text);
				format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { name });
				return "<a href=\"mailto:" + text + "?subject=" + format + "\" id=\"" + text2 + "\">" + valueToEncode2 + "</a>";
			}
			return "<span id=\"" + text2 + "\">" + valueToEncode2 + "</span>";
		}
		finally
		{
			if (personalPage == null)
			{
				sPSite.Close();
			}
		}
	}

	private static string GetEditProfileText(LocStringId stringId)
	{
		string format = StringResourceManager.GetString(stringId);
		string editProfileUrl = UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current);
		editProfileUrl = UrlUtility.SafeAppendQueryStringParameter(editProfileUrl, "keywords", "1");
		return string.Format(CultureInfo.CurrentCulture, format, new object[1] { SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(editProfileUrl)) });
	}

	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (CompatibilityLevel < 15)
		{
			if (m_fShowEmptyText)
			{
				string empty = string.Empty;
				if (OwnerProfile.IsSelf)
				{
					empty = GetEditProfileText(LocStringId.AskMeAbout_NoResultsSelf_Text);
				}
				else
				{
					empty = StringResourceManager.GetString(LocStringId.AskMeAbout_NoResults_Text);
					empty = string.Format(CultureInfo.CurrentCulture, empty, new object[1] { SPHttpUtility.HtmlEncode((string)OwnerProfile["PreferredName"].Value) });
				}
				writer.Write("<div style=\"padding: 5px 0px\">" + empty + "</div>");
				return;
			}
		}
		else
		{
			writer.Write("<div class=\"ms-profile-aboutMe\" id=\"" + ClientID + "_AboutMe\" tabindex=\"0\" role=\"region\" aria-label=\"" + HttpUtility.HtmlAttributeEncode(Title) + "\">");
			if (!ShowAboutMeOnly)
			{
				writer.WriteLine("<div class=\"ms-profile-editAndFollowLinks ms-soften\">");
				m_editButton.RenderControl(writer);
				m_followButton.RenderControl(writer);
				writer.WriteLine("</div>");
			}
			string text = OwnerProfile["AboutMe"].Value as string;
			if (ShowAboutMeOnly)
			{
				writer.AddAttribute(HtmlTextWriterAttribute.Class, "ms-profileImmersive-aboutMe");
				writer.RenderBeginTag(HtmlTextWriterTag.Div);
				RenderAboutMeSection(writer, text);
				writer.AddAttribute(HtmlTextWriterAttribute.Id, m_profileDetailsViewer.ID + ClientID);
				writer.RenderBeginTag(HtmlTextWriterTag.Div);
				m_profileDetailsViewer.RenderControl(writer);
				writer.RenderEndTag();
				writer.RenderEndTag();
			}
			else
			{
				if (OwnerProfile.IsSelf && m_fShowEmptyText && string.IsNullOrWhiteSpace(text))
				{
					writer.Write("<div id=\"emptyAboutMe_" + ClientID + "\" class=\"ms-askMeAbout-aboutMe\">" + GetEditProfileText(LocStringId.AskMeAbout_NoResultsSelf_Text15) + "</div></div>");
					return;
				}
				if (!string.IsNullOrWhiteSpace(text))
				{
					writer.Write("<div id=\"ProfileViewer_ValueAboutMe\" class=\"ms-askMeAbout-aboutMe\">");
					m_aboutMeValue.RenderControl(writer);
					writer.Write("</div>");
				}
			}
			writer.Write("</div>");
		}
		if (ShowAboutMeOnly)
		{
			return;
		}
		int num = ((m_propertyCollection.Count > 15) ? 15 : m_propertyCollection.Count);
		checked
		{
			int startIndex = m_propertyCollection.Count - 1;
			int num2 = m_propertyCollection.Count - num;
			if (CompatibilityLevel < 15)
			{
				string format = StringResourceManager.GetString(LocStringId.AskMeAbout_Heading_Text);
				format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { OwnerProfile["PreferredName"].Value.ToString() });
				writer.Write("<div class=\"ms-askmeabout-header\">");
				writer.Write(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(format));
				writer.Write("</div>");
				writer.Write("<div class=\"ms-askmeabout\">");
				RenderValues(writer, startIndex, num2);
				writer.Write("</div>");
			}
			else if (m_propertyCollection.ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
			{
				ProfilePropertyLoader profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
				if (profilePropertyLoader != null)
				{
					Term[] taxonomyTerms = profilePropertyLoader.GetTaxonomyTerms(m_propertyCollection);
					writer.Write(GetHeadingText(num, taxonomyTerms));
					if (num > 5 && num <= 15)
					{
						writer.Write("<div class=\"ms-askmeabout\">");
						RenderValues(writer, startIndex, num2);
						writer.Write("</div>");
					}
				}
			}
			if (num < m_propertyCollection.Count)
			{
				string attributeToEncode = "HiddenKeywordDiv_" + ClientID;
				writer.Write("<div id=\"");
				writer.Write(HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode));
				writer.Write("\" class=\"ms-askmeabout\"");
				if (CompatibilityLevel < 15)
				{
					writer.Write(" style=\"display:none\">");
				}
				else
				{
					writer.Write(" style=\"height:0px; overflow:hidden\">");
				}
				startIndex = num2 - 1;
				RenderValues(writer, startIndex, 0);
				writer.Write("</div>");
				string text2 = HttpEncodingUtility.HtmlAttributeEncode("ShowLink_" + ClientID);
				string text3 = HttpEncodingUtility.HtmlAttributeEncode("HideLink_" + ClientID);
				if (CompatibilityLevel < 15)
				{
					string valueToEncode = StringResourceManager.GetString(LocStringId.AskMeAbout_ShowKeywords_Text);
					string valueToEncode2 = StringResourceManager.GetString(LocStringId.AskMeAbout_HideKeywords_Text);
					writer.Write("<div class=\"ms-wpendline ms-askmeabout-footer\"></div>");
					writer.Write("<div class=\"ms-askmeabout-footer\">");
					writer.Write("<a style=\"padding-left:5px;\" id=\"" + text2 + "\" href=\"javascript:SP.SOD.executeFunc('portal.js', 'ShowHideKeywords', function () {ShowHideKeywords('" + HttpEncodingUtility.HtmlAttributeEncode(ClientID) + "', true);})\">");
					writer.Write("<img alt=\"\" id=\"" + text2 + "_img\" src=\"/_layouts/images/dlmax.gif\"/>");
					writer.Write(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode));
					writer.Write("</a>");
					writer.Write("<a style=\"padding-left:5px;display:none;\" id=\"" + text3 + "\" href=\"javascript:SP.SOD.executeFunc('portal.js', 'ShowHideKeywords', function () {ShowHideKeywords('" + HttpEncodingUtility.HtmlAttributeEncode(ClientID) + "', false);})\">");
					writer.Write("<img style=\"display:none;\" alt=\"\" id=\"" + text3 + "_img\" src=\"/_layouts/images/dlmin.gif\"/>");
					writer.Write(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode2));
					writer.Write("</a>");
					writer.Write("</div>");
					if (ShowAllKeywords)
					{
						string script = "ShowHideKeywords('" + HttpEncodingUtility.HtmlAttributeEncode(ClientID) + "', true);";
						SPPageContentManager.RegisterStartupScript(Page, GetType(), "ShowAllKeywords" + ClientID, script);
					}
				}
				else
				{
					string valueToEncode3 = StringResourceManager.GetString(LocStringId.AskMeAbout_ShowKeywords_Text15);
					string valueToEncode4 = StringResourceManager.GetString(LocStringId.AskMeAbout_HideKeywords_Text15);
					writer.Write("<div class=\"ms-askMeAbout-valuesFooter\">");
					writer.Write("<a class=\"ms-commandLink\" id=\"" + text2 + "\" href=\"javascript:SP.SOD.executeFunc('portal.js', 'ShowHideAskMeAboutKeywords', function() {ShowHideAskMeAboutKeywords('" + HttpEncodingUtility.HtmlAttributeEncode(ClientID) + "', true);})\">");
					writer.Write(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode3));
					writer.Write("</a>");
					writer.Write("<a class=\"ms-commandLink\" style=\"display:none;\" id=\"" + text3 + "\" href=\"javascript:SP.SOD.executeFunc('portal.js', 'ShowHideAskMeAboutKeywords', function () {ShowHideAskMeAboutKeywords('" + HttpEncodingUtility.HtmlAttributeEncode(ClientID) + "', false);})\">");
					writer.Write(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(valueToEncode4));
					writer.Write("</a>");
					writer.Write("</div>");
					if (ShowAllKeywords)
					{
						string script2 = "ShowHideAskMeAboutKeywords('" + HttpEncodingUtility.HtmlAttributeEncode(ClientID) + "', true)";
						SPPageContentManager.RegisterStartupScript(Page, GetType(), "ShowHideAskMeAboutKeywords" + ClientID, script2);
					}
				}
			}
			if (CompatibilityLevel < 15)
			{
				writer.Write("</div>");
			}
		}
	}

	private void RenderAboutMeSection(HtmlTextWriter writer, string strAboutMe)
	{
		checked
		{
			if (string.IsNullOrWhiteSpace(strAboutMe))
			{
				string text = (m_OwnerProfile.IsSelf ? "SPImmersiveProfileEmptyAboutMeSelfWriteClick" : "SPImmersiveProfileEmptyAboutMePokeLinkClick");
				string attributeToEncode = string.Format(CultureInfo.InvariantCulture, "if (typeof(document.currentEmptyAboutMeAskLinkClickInstance) == 'undefined')\r\n{{\r\n    document.currentEmptyAboutMeAskLinkClickInstance = 0;\r\n}}\r\nLogRUMExtendedAction('{0}', document.currentEmptyAboutMeAskLinkClickInstance++, null, (new Date()).getTime(), null);\r\n", new object[1] { text });
				string text2 = string.Format(CultureInfo.InvariantCulture, " onclick=\"{0}\" ", new object[1] { HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode) });
				if (m_OwnerProfile.IsSelf)
				{
					string text3 = string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,AboutMe_EmptyText_SelfProfile;", null, (uint)CultureInfo.CurrentUICulture.LCID)), new object[2]
					{
						string.Format(CultureInfo.InvariantCulture, "<a class='ms-italic ms-heroCommandLink' href='{0}' {1}>", new object[2]
						{
							UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current),
							text2
						}),
						"</a>"
					});
					writer.Write("<div id=\"emptyAboutMe_" + ClientID + "\" class=\"ms-askMeAbout-aboutMe\">" + text3 + "</div>");
					return;
				}
				string text4 = m_OwnerProfile["WorkEmail"].Value as string;
				SPUser currentUser = SPContext.Current.Web.CurrentUser;
				bool flag = !string.IsNullOrWhiteSpace(text4) && currentUser != null;
				string text5 = null;
				if (flag)
				{
					string text6 = string.Format(CultureInfo.CurrentCulture, SPUtility.GetLocalizedString("$Resources:spscore,AboutMe_Email_Body;", null, (uint)CultureInfo.CurrentUICulture.LCID), new object[3]
					{
						m_OwnerProfile.DisplayName,
						currentUser.Name,
						MySiteUserControlHelpers.GetPersonalPageUrl(m_OwnerProfile)
					});
					text6 = text6.Replace("<br/>", "%0D%0A");
					text6 = text6.Replace("?", "%3F");
					text5 = string.Format(CultureInfo.InvariantCulture, "<a class='ms-italic ms-heroCommandLink' href=\"mailto:{0}&subject={1}&body={2}\" {3}>", HttpEncodingUtility.HtmlAttributeEncode(text4), HttpEncodingUtility.HtmlAttributeEncode(SPUtility.GetLocalizedString("$Resources:spscore,AboutMe_Email_Subject;", null, (uint)CultureInfo.CurrentUICulture.LCID)), HttpEncodingUtility.HtmlAttributeEncode(text6), text2);
				}
				string text7 = string.Format(CultureInfo.CurrentCulture, SPHttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,AboutMe_EmptyText_OtherProfile;", null, (uint)CultureInfo.CurrentUICulture.LCID)), new object[3]
				{
					SPHttpUtility.HtmlEncode(m_OwnerProfile.DisplayName),
					flag ? text5 : string.Empty,
					flag ? "</a>" : string.Empty
				});
				writer.Write("<div id=\"emptyAboutMe_" + ClientID + "\" class=\"ms-askMeAbout-aboutMe\">" + text7 + "</div>");
				return;
			}
			writer.Write("<div id=\"ProfileViewer_ValueAboutMe\" class=\"ms-askMeAbout-aboutMe\">");
			string text8 = ClientID + "_aboutMe";
			string text9 = text8 + "_showMore";
			string text10 = text8 + "_showLess";
			writer.AddAttribute(HtmlConstants.Id, text8);
			writer.RenderBeginTag(HtmlConstants.Span);
			string text11 = SPHttpUtility.ConvertSimpleHtmlToText(strAboutMe, -1);
			if (text11.Length > 650)
			{
				string text12 = text11.Substring(0, 650);
				writer.Write(SPHttpUtility.HtmlEncode(text12));
				writer.RenderEndTag();
				string value = "this.style.display = 'none';\r\n                                                var showLessElement = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text10) + "');\r\n                                                showLessElement.style.display = '';\r\n                                                var aboutMeElement = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text8) + "');\r\n                                                aboutMeElement.innerHTML = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(text11) + "\";";
				string value2 = "this.style.display = 'none';\r\n                                                var showMoreElement = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text9) + "');\r\n                                                showMoreElement.style.display = '';\r\n                                                var aboutMeElement = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text8) + "');\r\n                                                aboutMeElement.innerHTML = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(text12) + "\";";
				writer.AddAttribute(HtmlConstants.Id, text9);
				writer.AddAttribute(HtmlConstants.OnClick, value);
				writer.AddAttribute(HtmlConstants.HRef, "#");
				writer.AddAttribute(HtmlTextWriterAttribute.Class, "ms-aboutMe-expandCollapseButtons ms-heroCommandLink");
				writer.RenderBeginTag(HtmlConstants.A);
				writer.Write(SPHttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,AboutMe_ExpandButton_Text;", null, (uint)CultureInfo.CurrentUICulture.LCID)));
				writer.RenderEndTag();
				writer.AddStyleAttribute(HtmlTextWriterStyle.Display, "none");
				writer.AddAttribute(HtmlConstants.Id, text10);
				writer.AddAttribute(HtmlConstants.OnClick, value2);
				writer.AddAttribute(HtmlConstants.HRef, "#");
				writer.AddAttribute(HtmlTextWriterAttribute.Class, "ms-aboutMe-expandCollapseButtons ms-heroCommandLink");
				writer.RenderBeginTag(HtmlConstants.A);
				writer.Write(SPHttpUtility.HtmlEncode(SPUtility.GetLocalizedString("$Resources:spscore,AboutMe_CollapseButton_Text;", null, (uint)CultureInfo.CurrentUICulture.LCID)));
				writer.RenderEndTag();
			}
			else
			{
				writer.Write(SPHttpUtility.HtmlEncode(text11));
				writer.RenderEndTag();
			}
			writer.Write("</div>");
		}
	}
}
