using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.Audience.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AudienceView : ProfileAdminPage
{
	internal const string strAudienceNameHiddenField = "__AudienceName__";

	private const string strPostLinkJSKey = "__PostLinkJS_";

	internal const string strOldRulesHiddenField = "__OldRules__";

	internal const string strQueryString_RuleNo = "RuleNo";

	private const string m_csHiddenAudienceCount = "__AudiencesCount__";

	private const string strRuleIDPrefix = "RuleNo_";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seDescription;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seOwner;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seCreateTime;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seLastPropUpdate;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seCompiled;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seNumMem;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seEvaluation;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seLastComp;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seErrors;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelHyperLink lnkChangeAud;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelHyperLink lnkViewMem;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelHyperLink lnkCompile;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusTable spRules;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelHyperLink lnkCreateRule;

	private AudienceManager m_AudMgr;

	private Microsoft.Office.Server.Audience.Audience m_Aud;

	private string m_sAudienceGuid;

	private string strQS_Page;

	private string strQS_FindText;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public AudienceView()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			strQS_Page = SPRequestParameterUtility.GetValue<string>(base.Request, "Page");
			strQS_Page = ((strQS_Page == null) ? string.Empty : strQS_Page);
			strQS_FindText = SPRequestParameterUtility.GetValue<string>(base.Request, "FindText");
			strQS_FindText = ((strQS_FindText == null) ? string.Empty : strQS_FindText);
			m_sAudienceGuid = SPRequestParameterUtility.GetValueCheckType<Guid>(base.Request, "AudienceGUID");
			if (m_sAudienceGuid == null || m_sAudienceGuid.Trim().Length == 0)
			{
				throw new Microsoft.SharePoint.Portal.WebControls.UIException(StringResourceManager.GetString(LocStringId.AudienceRuleList_Error_NoGuid));
			}
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__CanCallNew__", CanCallNew());
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__GotoEdit__", strGotoEdit());
			_LoadAudience();
			_LoadRules();
			SPPageContentManager.RegisterStartupScript(Page, GetType(), "__RuleFocus__", strSetFocus());
			base.OnLoad(e);
		}
		catch (Microsoft.SharePoint.Portal.WebControls.UIException ex)
		{
			PageLevelError1.ErrorText = ex.Message;
		}
		catch (Exception ex2)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593454u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceView.Page_Load(): {0}.", ex2);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		SPPageContentManager.RegisterHiddenField(this, "__PAGEACTION__", string.Empty);
		string hiddenFieldInitialValue = ((m_Aud == null) ? string.Empty : m_Aud.AudienceName);
		SPPageContentManager.RegisterHiddenField(this, "__AudienceName__", hiddenFieldInitialValue);
		if (!SPPageContentManager.IsClientScriptBlockRegistered(this, "__PostLinkJS_"))
		{
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "__PostLinkJS_", _GeneratePostLinkJS());
		}
		base.OnPreRender(e);
	}

	private void _LoadAudience()
	{
		m_AudMgr = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = m_AudMgr.Audiences;
		m_Aud = Utilities.GetAudienceByGUIDString(audiences, m_sAudienceGuid);
		SiteContext currentSiteContext = ProfileAdminPage.CurrentSiteContext;
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		StringValue pageTitle = PageTitle1;
		pageTitle.EncodedText = pageTitle.EncodedText + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MultPages_ColonSeparator_Label)) + " " + SPHttpUtility.HtmlEncode(m_Aud.AudienceName);
		StringValue pageHeader = PageHeader1;
		pageHeader.EncodedText = pageHeader.EncodedText + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MultPages_ColonSeparator_Label)) + " " + SPHttpUtility.HtmlEncode(m_Aud.AudienceName);
		lnkChangeAud.NavigateUrl = ProfileAdminPage.AppendApplicationIdToUri(HttpEncodingUtility.UrlPathEncode("Audience_Edit.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("AudienceGUID", m_sAudienceGuid) + "&" + SPHttpUtility.UrlKeyValueEncode("Page", strQS_Page) + "&" + SPHttpUtility.UrlKeyValueEncode("FindText", strQS_FindText));
		lnkViewMem.NavigateUrl = ProfileAdminPage.AppendApplicationIdToUri(HttpEncodingUtility.UrlPathEncode("Audience_MemberList.aspx") + "?" + SPHttpUtility.UrlKeyValueEncode("AudienceGUID", m_sAudienceGuid) + "&" + SPHttpUtility.UrlKeyValueEncode("Page", strQS_Page) + "&" + SPHttpUtility.UrlKeyValueEncode("FindText", strQS_FindText));
		if (lnkCompile != null)
		{
			lnkCompile.NavigateUrl = "javascript:PostWithAudienceName()";
		}
		seName.Value1 = m_Aud.AudienceName;
		seDescription.Value1 = m_Aud.AudienceDescription;
		seOwner.Value1 = m_Aud.OwnerAccountName;
		seLastPropUpdate.Value1 = SPUtility.FormatDate(contextWeb, m_Aud.LastPropertyUpdate, SPDateFormat.DateTime);
		seCreateTime.Value1 = SPUtility.FormatDate(contextWeb, m_Aud.CreateTime, SPDateFormat.DateTime);
		seCompiled.Value1LocId = (AudienceUIGlobal.IsAudienceNewOrChanged(m_Aud.LastCompilation, m_Aud.LastRuleUpdate) ? LocStringId.AudienceView_AudSetting_Status_Compiled_No_Text : LocStringId.AudienceView_AudSetting_Status_Compiled_Yes_Text);
		try
		{
			m_Aud.GetMembership();
			seNumMem.Value1 = ((m_Aud.LastCompilation == new DateTime(1, 1, 1)) ? StringResourceManager.GetString(LocStringId.AudienceView_AudSetting_Status_NumMem_NoComp_Text) : AdminUIGlobal.ToStringWithNumberFormat(m_Aud.MemberShipCount, currentSiteContext, 0));
		}
		catch (AudienceInCompilationException)
		{
			seNumMem.Value1LocId = LocStringId.AudienceView_AudSetting_Status_NumMem_Computing_Text;
		}
		seEvaluation.Value1 = ((AudienceGroupOperation.AUDIENCE_AND_OPERATION == m_Aud.GroupOperation) ? StringResourceManager.GetString(LocStringId.AudienceView_AudSetting_Status_Evaluation_All_Text) : StringResourceManager.GetString(LocStringId.AudienceView_AudSetting_Status_Evaluation_Any_Text));
		seLastComp.Value1 = ((m_Aud.LastCompilation != new DateTime(1, 1, 1)) ? SPUtility.FormatDate(contextWeb, m_Aud.LastCompilation, SPDateFormat.DateTime) : StringResourceManager.GetString(LocStringId.AudienceView_AudSetting_Status_LastComp_NoComp_Text));
		if (m_Aud.LastError == null || m_Aud.LastError.Trim().Length == 0)
		{
			seErrors.Value1 = StringResourceManager.GetString(LocStringId.AudienceView_AudSetting_Status_Errors_NoError_Text);
			return;
		}
		seErrors.Value1 = m_Aud.LastError;
		seErrors.Value1Color = "red";
	}

	private void _LoadRules()
	{
		if (!AudienceUIGlobal.CheckIsEditable(m_Aud, PageLevelError1, spRules))
		{
			return;
		}
		ArrayList audienceRules = m_Aud.AudienceRules;
		lnkCreateRule.AllowScriptInUrl = true;
		lnkCreateRule.NavigateUrl = "javascript:if (CanCallNew()) GoToEdit('" + SPHttpUtility.EcmaScriptStringLiteralEncode(m_sAudienceGuid) + "', 0);";
		int num = 0;
		if (audienceRules != null)
		{
			num = checked(audienceRules.Count + 1) / 2;
		}
		SPPageContentManager.RegisterHiddenField(Page, "__AudiencesCount__", num.ToString(NumberFormatInfo.InvariantInfo));
		SerializeToForm(audienceRules);
		checked
		{
			if (audienceRules != null)
			{
				Hashtable leftContentList = AudienceUIGlobal.GetLeftContentList(m_AudMgr);
				Hashtable operatorList = AudienceUIGlobal.GetOperatorList(m_AudMgr);
				UserProfileManager currentUserProfileManager = ProfileAdminPage.CurrentUserProfileManager;
				MemberGroupManager memberGroups = currentUserProfileManager.GetMemberGroups();
				for (int i = 0; i < audienceRules.Count; i += 2)
				{
					int num2 = unchecked(i / 2) + 1;
					ControlPanelStatusRow controlPanelStatusRow = new ControlPanelStatusRow();
					string leftContent = ((AudienceRuleComponent)m_Aud.AudienceRules[i]).LeftContent;
					string text = ((AudienceRuleComponent)m_Aud.AudienceRules[i]).RightContent;
					AudienceLeftContent audienceLeftContent = ((leftContent == null) ? null : ((AudienceLeftContent)leftContentList[leftContent]));
					controlPanelStatusRow.Label = ((audienceLeftContent == null) ? string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.AudienceAdmin_NonExistentProperty_Label), new object[1] { leftContent }) : audienceLeftContent.DisplayName);
					controlPanelStatusRow.AllowScriptInUrl = true;
					controlPanelStatusRow.LabelNavigateUrl = "javascript:GoToEdit('" + SPHttpUtility.EcmaScriptStringLiteralEncode(m_sAudienceGuid) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(num2.ToString(NumberFormatInfo.InvariantInfo)) + "');";
					controlPanelStatusRow.Value1 = (string)operatorList[((AudienceRuleComponent)m_Aud.AudienceRules[i]).Operator];
					if (audienceLeftContent != null)
					{
						switch (audienceLeftContent.DataType)
						{
						case "bit":
							controlPanelStatusRow.Value2 = ((text == "1") ? StringResourceManager.GetString(LocStringId.AudienceRuleNewEdit_BooleanTrue_Text) : StringResourceManager.GetString(LocStringId.AudienceRuleNewEdit_BooleanFalse_Text));
							break;
						case "datetime":
							controlPanelStatusRow.Value2 = AudienceUIGlobal.GetDateStringValue(audienceLeftContent.DataTypeName, SPContext.Current.Web.RegionalSettings.TimeZone.LocalTimeToUTC(DateTime.Parse(text, CultureInfo.InvariantCulture.DateTimeFormat)));
							break;
						default:
							if (StringSupport.StringCompareInvariantCulture(leftContent, AudienceGlobal.DL, ignoreCase: false) == 0)
							{
								try
								{
									text = memberGroups.GetMemberGroupBySourceAndSourceReference(PrivacyPolicyIdConstants.MembershipsFromDistributionLists, text).DisplayName;
								}
								catch (MemberGroupNotFoundException)
								{
									text = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.AudienceAdmin_NonExistentGroup_Label), new object[1] { text });
								}
								catch (Exception ex2)
								{
									ULS.SendTraceTag(929593455u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceView._LoadRules()", ex2);
								}
							}
							else if (audienceLeftContent.IsTaxonomic)
							{
								Guid guid = new Guid(text);
								if (guid != Guid.Empty)
								{
									UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
									TaxonomySession taxonomySession = currentApplicationProxy.GetTaxonomySession(ProfileAdminPage.CurrentPartitionId);
									Term term = taxonomySession.DefaultKeywordsTermStore.GetTerm(guid);
									bool flag = true;
									text = string.Empty;
									foreach (Label label in term.Labels)
									{
										if (flag)
										{
											flag = false;
										}
										else
										{
											text += ", ";
										}
										text += label.Value;
									}
								}
							}
							controlPanelStatusRow.Value2 = text;
							break;
						}
					}
					else
					{
						controlPanelStatusRow.Value2 = text;
					}
					controlPanelStatusRow.ID = "RuleNo_" + num2;
					spRules.Controls.Add(controlPanelStatusRow);
				}
			}
			if (spRules.Controls.Count == 0)
			{
				ControlPanelStatusRow controlPanelStatusRow2 = new ControlPanelStatusRow();
				controlPanelStatusRow2.LabelLocId = LocStringId.AudienceView_Rules_Status_NoRule_Text;
				spRules.Controls.Add(controlPanelStatusRow2);
			}
		}
	}

	private void SerializeToForm(ArrayList OldRules)
	{
		XmlSerializer xmlSerializer = null;
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				xmlSerializer = new XmlSerializer(typeof(ArrayList), new Type[1] { typeof(AudienceRuleComponent) });
			}
		}
		catch
		{
			throw;
		}
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
		xmlSerializer.Serialize(xmlTextWriter, OldRules);
		SPPageContentManager.RegisterHiddenField(Page, "__OldRules__", stringWriter.ToString());
		xmlTextWriter.Close();
	}

	internal ArrayList DeserializeOldRulesFromForm()
	{
		return DeserializeOldRules(SPRequestParameterUtility.GetValue<string>(Page.Request, "__OldRules__", SPRequestParameterSource.Form));
	}

	internal static ArrayList DeserializeOldRules(string strSerializedXML)
	{
		ArrayList result = new ArrayList();
		if (strSerializedXML != null)
		{
			XmlSerializer xmlSerializer = null;
			try
			{
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					xmlSerializer = new XmlSerializer(typeof(ArrayList), new Type[1] { typeof(AudienceRuleComponent) });
				}
			}
			catch
			{
				throw;
			}
			StringReader input = new StringReader(strSerializedXML);
			XmlTextReader xmlTextReader = new XmlTextReader(input);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			result = (ArrayList)xmlSerializer.Deserialize(xmlTextReader);
			xmlTextReader.Close();
		}
		return result;
	}

	private string CanCallNew()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n\t\t\t\t\tfunction CanCallNew()\r\n\t\t\t\t\t{\r\n\t\t\t\t\t\tcount = document.forms[0]." + SPHttpUtility.NoEncode("__AudiencesCount__") + ".value\r\n\t\t\t\t\t\tif (count >= " + SPHttpUtility.NoEncode(25.ToString(NumberFormatInfo.InvariantInfo)) + ")\r\n\t\t\t\t\t\t{\r\n\t\t\t\t\t\t\talert(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.AudienceRuleList_Error_TooManyRules)) + "\");\r\n\t\t\t\t\t\t\treturn false;\r\n\t\t\t\t\t\t}\r\n\t\t\t\t\t\telse\r\n\t\t\t\t\t\t\treturn true;\r\n\t\t\t\t\t}\t\r\n\t\t\t");
		return stringBuilder.ToString();
	}

	private string strGotoEdit()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		SPPageContentManager.RegisterHiddenField(Page, "AudienceGUID", string.Empty);
		SPPageContentManager.RegisterHiddenField(Page, "Page", "0");
		SPPageContentManager.RegisterHiddenField(Page, "FindText", string.Empty);
		SPPageContentManager.RegisterHiddenField(Page, "ruleno", string.Empty);
		stringBuilder.Append("\r\n\t\t\t\t\tfunction GoToEdit(AudienceGUID, RuleNo)\r\n\t\t\t\t\t{   \r\n                        CreateHidden('" + SPHttpUtility.EcmaScriptStringLiteralEncode("AudienceGUID") + "',AudienceGUID);\r\n                        CreateHidden('" + SPHttpUtility.EcmaScriptStringLiteralEncode("Page") + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(strQS_Page) + "');\r\n                        CreateHidden('" + SPHttpUtility.EcmaScriptStringLiteralEncode("FindText") + "','" + SPHttpUtility.EcmaScriptStringLiteralEncode(strQS_FindText) + "');\r\n                        \r\n                        if (RuleNo > 0)\r\n                        {\r\n                            CreateHidden('ruleno',RuleNo);\r\n                        }\r\n\r\n                        " + Page.ClientScript.GetPostBackEventReference(new PostBackOptions(this, string.Empty, ProfileAdminPage.AppendApplicationIdToUri("Audience_DefRuleEdit.aspx"), autoPostBack: false, requiresJavaScriptProtocol: false, trackFocus: false, clientSubmit: true, performValidation: false, string.Empty)) + ";\r\n\t\t\t\t\t}\r\n                    function CreateHidden(id, value)\r\n                    {\r\n                        var newHidden = document.getElementById(id);\r\n                        newHidden.value=value;\r\n                    }\r\n\t\t\t");
		return stringBuilder.ToString();
	}

	private string strSetFocus()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "RuleNo");
		stringBuilder.Append("\r\n\t\t\t\t\tIDToFocus = '" + SPHttpUtility.EcmaScriptStringLiteralEncode("RuleNo_" + ((value == null) ? "" : value)) + "';\r\n\t\t\t\t\tItemToFocus = document.all.item(IDToFocus);\r\n\t\t\t\t\tif (null != ItemToFocus) ItemToFocus.focus();\r\n\t\t\t");
		return stringBuilder.ToString();
	}

	private string _GeneratePostLinkJS()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n\t\t\t\t\tfunction PostWithAudienceName()\r\n\t\t\t\t\t{\t\r\n\t\t\t\t\t\tdocument.forms[0].elements[\"" + SPHttpUtility.EcmaScriptStringLiteralEncode("__PAGEACTION__") + "\"].value = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode("START") + "\"; \r\n\t\t\t\t\t\t" + Page.ClientScript.GetPostBackEventReference(new PostBackOptions(this, string.Empty, ProfileAdminPage.AppendApplicationIdToUri("Audience_Sched.aspx"), autoPostBack: false, requiresJavaScriptProtocol: false, trackFocus: false, clientSubmit: true, performValidation: false, string.Empty)) + ";\r\n\t\t\t\t\t}\r\n\t\t\t");
		return stringBuilder.ToString();
	}
}
