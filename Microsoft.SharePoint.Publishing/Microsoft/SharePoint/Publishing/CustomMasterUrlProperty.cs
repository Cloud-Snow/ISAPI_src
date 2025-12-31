using Microsoft.SharePoint.Publishing.Mobile;

namespace Microsoft.SharePoint.Publishing;

internal class CustomMasterUrlProperty : InheritableStringProperty
{
	private bool setMappingsFile;

	protected override string InheritFlagPropertyName => "__InheritsCustomMasterUrl";

	internal bool SetMappingsFile
	{
		get
		{
			return setMappingsFile;
		}
		set
		{
			setMappingsFile = value;
		}
	}

	internal MasterPageMappingsFile MappingsFile { get; set; }

	public CustomMasterUrlProperty(PublishingWeb area)
		: base(area)
	{
	}

	protected override string GetDirectValue(SPWeb web)
	{
		if (setMappingsFile)
		{
			MappingsFile = new MasterPageMappingsFile(web);
		}
		return web.CustomMasterUrl;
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
				web.CustomMasterUrl = value;
				SetDirectChannelSpecificValue(web);
			}
		}
	}

	private void SetDirectChannelSpecificValue(SPWeb web)
	{
		if (MappingsFile == null || !(MappingsFile.Web.ID != web.ID))
		{
			return;
		}
		MasterPageMappingsFile masterPageMappingsFile = new MasterPageMappingsFile(web, isElevatedWeb: false, MappingsFile.Web);
		foreach (string key in MappingsFile.Keys)
		{
			MappingTargetMasterPage mappingTargetMasterPage = MappingsFile[key];
			masterPageMappingsFile[key].MasterPageUrl = mappingTargetMasterPage.MasterPageUrl;
		}
		masterPageMappingsFile.Update();
	}
}
