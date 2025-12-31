using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialRestPostCreationData", ServerTypeId = "330A9A57-2B1E-499D-B5DB-93953C5C5001", ValueObject = true)]
public class SPSocialRestPostCreationData
{
	[ClientCallableProperty(Name = "ID")]
	public string ID { get; set; }

	[ClientCallableProperty(Name = "creationData")]
	public SPSocialPostCreationData PostCreationData { get; set; }
}
