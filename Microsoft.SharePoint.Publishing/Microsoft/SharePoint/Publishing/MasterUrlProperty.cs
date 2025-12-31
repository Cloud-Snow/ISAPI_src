namespace Microsoft.SharePoint.Publishing;

internal class MasterUrlProperty : InheritableStringProperty
{
	protected override string InheritFlagPropertyName => "__InheritsMasterUrl";

	public MasterUrlProperty(PublishingWeb area)
		: base(area)
	{
	}

	protected override string GetDirectValue(SPWeb web)
	{
		return web.MasterUrl;
	}

	internal override void SetDirectValue(string value, SPWeb web)
	{
		if (web.IsAppWeb)
		{
			return;
		}
		using SPWeb sPWeb = web.Site.OpenWeb(value, requireExactUrl: false);
		SPFile file = sPWeb.GetFile(value);
		if (file.Exists && file.Item != null && file.Item.Fields.ContainsField("UIVersion"))
		{
			string text = file.Item["UIVersion"] as string;
			if (!string.IsNullOrEmpty(text))
			{
				text = text.Replace(SPFieldMultiChoiceValue.Delimiter, ";");
			}
			if (CommonUtilities.UIVersionsAreCompatible(web.UIVersion, text))
			{
				web.MasterUrl = value;
			}
		}
	}
}
