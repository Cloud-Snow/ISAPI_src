using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostDefinitionData", ServerTypeId = "0DEA3DB3-D522-4691-AB98-9B5FFE6A613F", ValueObject = true)]
public class SPSocialPostDefinitionData
{
	[ClientCallableProperty]
	public string Name { get; set; }

	[ClientCallableProperty]
	public SPSocialPostDefinitionDataItem[] Items { get; set; }

	internal static SocialPostDefinitionData ToClient(SPSocialPostDefinitionData definitionData)
	{
		if (definitionData != null)
		{
			SocialPostDefinitionData socialPostDefinitionData = new SocialPostDefinitionData();
			socialPostDefinitionData.Name = definitionData.Name;
			socialPostDefinitionData.Items = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(definitionData.Items, SPSocialPostDefinitionDataItem.ToClient);
			return socialPostDefinitionData;
		}
		return null;
	}
}
