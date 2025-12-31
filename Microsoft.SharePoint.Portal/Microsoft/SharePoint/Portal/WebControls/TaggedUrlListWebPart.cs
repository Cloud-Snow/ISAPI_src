using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:TaggedUrlListWebPart")]
public sealed class TaggedUrlListWebPart : WebPartLoc
{
	private Guid _termID;

	private string _termName;

	private bool _isAvailableSearch;

	private bool _isFASTSearch;

	private int scopeDay = 60;

	[DefaultValue(60)]
	[Personalizable(PersonalizationScope.Shared)]
	[Resources("TaggedUrl_ScopeDate", "Webpart__Custome_Property_Text", "TaggedUrl_ScopeDate")]
	[WebBrowsable(true)]
	[WebPartStorage(Storage.Shared)]
	public int ScopeDay
	{
		get
		{
			return scopeDay;
		}
		set
		{
			scopeDay = value;
		}
	}

	private string MainID => ClientID + "mainArea";

	private string Main2ID => ClientID + "main2Area";

	private string ContentsID => ClientID + "contensArea";

	private string LoadingID => ClientID + "loadlingArea";

	private string ErrorID => ClientID + "errorArea";

	private string InitObjAllFunc => ClientID + "fnSwitchToAll";

	private string InitObjWithinFunc => ClientID + "fnSwitchToWithin";

	private string ObjAll => ClientID + "objAll";

	private string ObjWithin => ClientID + "objWithin";

	private string LnkIDAll => ClientID + "lnka";

	private string LnkIDWithin => ClientID + "lnkw";

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		return new ToolPart[2]
		{
			new CustomPropertyToolPart(),
			new WebPartToolPart()
		};
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!(Page is TagProfileWebPartPage))
		{
			Enabled = false;
			return;
		}
		try
		{
			_termID = new Guid(Page.Request[SocialTagUtility.TermIDQueryString]);
			SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
			if (searchServiceApplicationProxy == null)
			{
				_isAvailableSearch = false;
			}
			else
			{
				_isAvailableSearch = true;
				SearchServiceApplicationInfo searchServiceApplicationInfo = searchServiceApplicationProxy.GetSearchServiceApplicationInfo();
				if (searchServiceApplicationInfo != null && searchServiceApplicationInfo.DefaultSearchProvider == SearchProvider.FASTSearch)
				{
					_isFASTSearch = true;
				}
			}
		}
		catch (ArgumentNullException)
		{
			Visible = false;
			return;
		}
		catch (FormatException)
		{
			Visible = false;
			return;
		}
		catch (SearchServiceNotFoundException)
		{
			_isAvailableSearch = false;
		}
		if (Enabled)
		{
			Term term = SocialTagUtility.GetTerm(_termID);
			_termName = term.Name;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Enabled)
		{
			CssRegistration.Register("core.css");
			CssRegistration.Register("Themable/portal.css");
			CssRegistration.Register("socialdata.css");
			ScriptLink.RegisterScriptAfterUI(Page, "SP.js", localizable: false, defer: true);
			ScriptLink.RegisterScriptAfterUI(Page, "SP.Core.js", localizable: false, defer: true);
			ScriptLink.RegisterScriptAfterUI(Page, "SocialTag.js", localizable: false, defer: true);
			RenderScript();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		if (!Enabled)
		{
			writer.Write("<div disabled=\"disabled\">");
			writer.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TagProfilePage_WebPartNotAvailable)));
			writer.Write("</div>");
			return;
		}
		if (!_isFASTSearch)
		{
			writer.Write("<div class='ms-taggedItemsView'>");
			writer.Write("<span class='view'>" + StringResourceManager.GetString(LocStringId.TaggedUrl_Caption_View) + " </span>");
			writer.Write(CreateLinkAllHtml());
			writer.Write(" | ");
			writer.Write(CreateLinkWithinHtml());
			writer.Write("</div>");
		}
		writer.Write("<span id=\"" + MainID + "\"></span>");
		writer.Write("<span id=\"" + Main2ID + "\"></span>");
		writer.Write("<div id=\"" + ContentsID + "\"></div>");
		writer.Write("<div id=\"" + LoadingID + "\" style=\"display:none\"><center><img src=\"" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "hig_progcircle_loading24.gif") + "\" alt=\"" + StringResourceManager.GetString(LocStringId.KpiListWebPart_LongRunningOp_IconAlt_Text) + "\" style=\"border-width:0px;margin-top:5px;\" /></center></div>");
		writer.Write("<div style=\"display:none;padding:5px;\" class=\"ms-errorinl\" id=\"" + ErrorID + "\">");
		writer.Write(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TagProfile_Generic_Error)));
		writer.Write("</div>");
	}

	private void RenderScript()
	{
		string valueToEncode = SearchUrlHandler.BuildSearchUrlWithKeyword("SocialTagId:\"" + _termID.ToString("D", CultureInfo.InvariantCulture) + "\"");
		string text = WCUtil.EcmaText(false, LocStringId.TaggedUrl_Message_NavigateSearch, SPHttpUtility.HtmlEncode(_termName), SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(valueToEncode)));
		if (!_isFASTSearch)
		{
			string value = WCUtil.EcmaText(true, LocStringId.TaggedUrl_Nodata1, _termName);
			string value2 = WCUtil.EcmaText(false, LocStringId.TaggedUrl_Message_SeeAll, SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(valueToEncode)));
			string value3 = WCUtil.EcmaText(htmlEncode: true, LocStringId.TaggedUrl_Message_UnavailableSearch);
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("var " + ObjAll + ";");
			stringBuilder.Append("function ");
			stringBuilder.Append(InitObjAllFunc);
			stringBuilder.Append("(){var o = new Microsoft.SharePoint.SocialData.TaggedSearchControl($get('");
			stringBuilder.Append(MainID);
			stringBuilder.Append("'),$get('");
			stringBuilder.Append(ContentsID);
			stringBuilder.Append("'),$get('");
			stringBuilder.Append(LoadingID);
			stringBuilder.Append("'),$get('");
			stringBuilder.Append(ErrorID);
			stringBuilder.Append("'));");
			stringBuilder.Append("o['TermID']='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(_termID.ToString("D", CultureInfo.InvariantCulture)));
			stringBuilder.Append("';");
			stringBuilder.Append("o['MaxItems']='");
			stringBuilder.Append("15");
			stringBuilder.Append("';");
			stringBuilder.Append("o['ResError']='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TagProfile_Generic_Error))));
			stringBuilder.Append("';");
			stringBuilder.Append("o['ResAltOfTag']='");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.TaggedUrl_ImageAlt_RelatedTags))));
			stringBuilder.Append("';");
			stringBuilder.Append("o['MsgNoDataL1']='");
			stringBuilder.Append(value);
			stringBuilder.Append("';");
			stringBuilder.Append("o['MsgNoDataL2']='");
			stringBuilder.Append(text);
			stringBuilder.Append("';");
			stringBuilder.Append("o['MsgSeeAll']='");
			stringBuilder.Append(value2);
			stringBuilder.Append("';");
			stringBuilder.Append("o['MsgUnavailableSearch']='");
			stringBuilder.Append(value3);
			stringBuilder.Append("';");
			stringBuilder.Append("o['IsAvailableSearch']='");
			stringBuilder.Append(_isAvailableSearch ? '1' : '0');
			stringBuilder.Append("';");
			stringBuilder.Append(ObjAll + " = o;");
			stringBuilder.Append("o.initialize();");
			stringBuilder.Append("}");
			stringBuilder.Append("ExecuteOrDelayUntilScriptLoaded(");
			stringBuilder.Append(InitObjAllFunc);
			stringBuilder.Append(",'SocialTag.js');");
			SPPageContentManager.RegisterStartupScript(Page, GetType(), InitObjAllFunc, stringBuilder.ToString());
		}
		string value4 = WCUtil.EcmaText(true, LocStringId.TaggedUrl_Nodata2, _termName, scopeDay.ToString(CultureInfo.InvariantCulture));
		StringBuilder stringBuilder2 = new StringBuilder();
		stringBuilder2.Append("var " + ObjWithin + ";");
		stringBuilder2.Append("function ");
		stringBuilder2.Append(InitObjWithinFunc);
		stringBuilder2.Append("(){");
		stringBuilder2.Append("var o = new Microsoft.SharePoint.SocialData.TaggedUrlList($get('");
		stringBuilder2.Append(Main2ID);
		stringBuilder2.Append("'),$get('");
		stringBuilder2.Append(ContentsID);
		stringBuilder2.Append("'),$get('");
		stringBuilder2.Append(LoadingID);
		stringBuilder2.Append("'),$get('");
		stringBuilder2.Append(ErrorID);
		stringBuilder2.Append("'));");
		stringBuilder2.Append("o[\"ScopeDay\"]=");
		stringBuilder2.Append(checked(-1 * ScopeDay).ToString(CultureInfo.InvariantCulture));
		stringBuilder2.Append(";");
		stringBuilder2.Append("o[\"TermID\"]='");
		stringBuilder2.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(_termID.ToString("D", CultureInfo.InvariantCulture)));
		stringBuilder2.Append("';");
		stringBuilder2.Append("o[\"TermName\"]='");
		stringBuilder2.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(_termName));
		stringBuilder2.Append("';");
		stringBuilder2.Append("o[\"ResTaggedBy\"]='");
		stringBuilder2.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.TaggedUrl_TaggedBy)));
		stringBuilder2.Append("';");
		stringBuilder2.Append("o[\"ResPersonCount\"]='");
		stringBuilder2.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TaggedUrl_PersonCount))));
		stringBuilder2.Append("';");
		stringBuilder2.Append("o[\"ResDialgTitle\"]='");
		stringBuilder2.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TaggedUrl_PeopleDialogTitle))));
		stringBuilder2.Append("';");
		stringBuilder2.Append("o[\"ResAltOfPeople\"]='");
		stringBuilder2.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(HttpEncodingUtility.HtmlAttributeEncode(StringResourceManager.GetString(LocStringId.TaggedUrl_ImageAlt_People))));
		stringBuilder2.Append("';");
		stringBuilder2.Append("o['MsgNoDataL1']='");
		stringBuilder2.Append(value4);
		stringBuilder2.Append("';");
		stringBuilder2.Append("o['MsgNoDataL2']='");
		stringBuilder2.Append((!_isFASTSearch) ? text : string.Empty);
		stringBuilder2.Append("';");
		stringBuilder2.Append(ObjWithin + " = o;");
		if (_isFASTSearch)
		{
			stringBuilder2.Append("o.initialize();");
		}
		stringBuilder2.Append("}");
		stringBuilder2.Append("ExecuteOrDelayUntilScriptLoaded(");
		stringBuilder2.Append(InitObjWithinFunc);
		stringBuilder2.Append(",'SocialTag.js');");
		SPPageContentManager.RegisterStartupScript(Page, GetType(), InitObjWithinFunc, stringBuilder2.ToString());
	}

	private string CreateLinkAllHtml()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<a id='");
		stringBuilder.Append(LnkIDAll);
		stringBuilder.Append("' class='select' href='javascript:;' onclick=\"javascript:$get('");
		stringBuilder.Append(ContentsID);
		stringBuilder.Append("').innerHTML='';");
		stringBuilder.Append("$get('" + LnkIDAll + "').className='select';");
		stringBuilder.Append("$get('" + LnkIDWithin + "').className='default';");
		stringBuilder.Append(ObjAll);
		stringBuilder.Append(".initialize();return false;");
		stringBuilder.Append("\">");
		stringBuilder.Append(WCUtil.Text(htmlEncode: true, LocStringId.TaggedUrl_Link_All));
		stringBuilder.Append("</a>");
		return stringBuilder.ToString();
	}

	private string CreateLinkWithinHtml()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<a id='");
		stringBuilder.Append(LnkIDWithin);
		stringBuilder.Append("' class='default' href='javascript:;' onclick=\"javascript:$get('");
		stringBuilder.Append(ContentsID);
		stringBuilder.Append("').innerHTML='';");
		stringBuilder.Append("$get('" + LnkIDAll + "').className='default';");
		stringBuilder.Append("$get('" + LnkIDWithin + "').className='select';");
		stringBuilder.Append(ObjWithin);
		stringBuilder.Append(".initialize();return false;");
		stringBuilder.Append("\">");
		stringBuilder.Append(WCUtil.Text(true, LocStringId.TaggedUrl_Link_Popular, scopeDay.ToString(CultureInfo.InvariantCulture)));
		stringBuilder.Append("</a>");
		return stringBuilder.ToString();
	}

	public TaggedUrlListWebPart()
	{
	}
}
