using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class SummaryLinkItemEcbMenu : SummaryLinkEcbMenu
{
	private string itemId;

	public string ItemId
	{
		get
		{
			return itemId;
		}
		set
		{
			itemId = value;
		}
	}

	public SummaryLinkItemEcbMenu()
	{
		base.ImageAlternativeText = Resources.GetString("SummaryLinkAltLinkEditMenu");
	}

	protected override void Render(HtmlTextWriter output)
	{
		SummaryLink tokenValuesForItem = base.OwningControl.SummaryLinkValue.SummaryLinks[ItemId];
		setTokenValuesForItem(tokenValuesForItem);
		base.Render(output);
	}

	private void setTokenValuesForItem(SummaryLink link)
	{
		base.TokenNamesAndValues.Add("mode", SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.UrlKeyValueEncode("Edit")));
		base.TokenNamesAndValues.Add("loginname", SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.UrlKeyValueEncode(link.LoginName)));
		base.TokenNamesAndValues.Add("linkid", SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.UrlKeyValueEncode(link.Order.ToString(CultureInfo.InvariantCulture))));
		base.TokenNamesAndValues.Add("sipaddress", SPHttpUtility.EcmaScriptStringLiteralEncode(link.SipAddress));
		base.TokenNamesAndValues.Add("title", SPHttpUtility.EcmaScriptStringLiteralEncode(link.Title));
		base.TokenNamesAndValues.Add("description", SPHttpUtility.EcmaScriptStringLiteralEncode(link.Description));
		base.TokenNamesAndValues.Add("linkurl", SPHttpUtility.EcmaScriptStringLiteralEncode(link.LinkUrl));
		base.TokenNamesAndValues.Add("linktooltip", SPHttpUtility.EcmaScriptStringLiteralEncode(link.LinkToolTip));
		base.TokenNamesAndValues.Add("imageurl", SPHttpUtility.EcmaScriptStringLiteralEncode(link.ImageUrl));
		base.TokenNamesAndValues.Add("imagealttext", SPHttpUtility.EcmaScriptStringLiteralEncode(link.ImageUrlAltText));
		base.TokenNamesAndValues.Add("styles", base.OwningControl.getEncodedStyleQueryStringValue(SummaryLinkWebPart.styleType.Link));
		string itemDisplayName = base.OwningControl.getItemDisplayName(link.Style);
		base.TokenNamesAndValues.Add("style", SPHttpUtility.EcmaScriptStringLiteralEncode(itemDisplayName));
		base.TokenNamesAndValues.Add("openinnewwindow", SPHttpUtility.EcmaScriptStringLiteralEncode(link.OpenInNewWindow.ToString(CultureInfo.InvariantCulture)));
		base.TokenNamesAndValues.Add("groups", base.OwningControl.getEncodedGroupQueryStringValue());
		base.TokenNamesAndValues.Add("group", SPHttpUtility.EcmaScriptStringLiteralEncode(link.Group));
		base.TokenNamesAndValues.Add("postBackReference", base.OwningControl.getEncodedPostBackEventReference());
	}
}
