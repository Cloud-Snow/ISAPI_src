using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class SummaryLinkGroupEcbMenu : SummaryLinkEcbMenu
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

	public SummaryLinkGroupEcbMenu()
	{
		base.ImageAlternativeText = Resources.GetString("SummaryLinkAltGroupEditMenu");
	}

	protected override void Render(HtmlTextWriter output)
	{
		SummaryLink tokenValuesForGroup = base.OwningControl.SummaryLinkValue.SummaryLinks[ItemId];
		setTokenValuesForGroup(tokenValuesForGroup);
		base.Render(output);
	}

	private void setTokenValuesForGroup(SummaryLink link)
	{
		base.TokenNamesAndValues.Add("mode", SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.UrlKeyValueEncode("Edit")));
		base.TokenNamesAndValues.Add("linkid", SPHttpUtility.EcmaScriptStringLiteralEncode(SPHttpUtility.UrlKeyValueEncode(link.Order.ToString(CultureInfo.InvariantCulture))));
		base.TokenNamesAndValues.Add("group", SPHttpUtility.EcmaScriptStringLiteralEncode(link.Title));
		base.TokenNamesAndValues.Add("groups", base.OwningControl.getEncodedGroupQueryStringValue());
		base.TokenNamesAndValues.Add("postBackReference", base.OwningControl.getEncodedPostBackEventReference());
	}
}
