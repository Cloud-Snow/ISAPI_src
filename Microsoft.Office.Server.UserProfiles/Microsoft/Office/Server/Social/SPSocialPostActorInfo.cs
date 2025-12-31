using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPostActorInfo", ServerTypeId = "255E9B47-C24C-414E-9ECC-23E42CC7042B", ValueObject = true)]
public class SPSocialPostActorInfo
{
	[ClientCallableProperty(SetProperty = false)]
	public int[] Indexes { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int TotalCount { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public bool IncludesCurrentUser { get; internal set; }

	internal static SPSocialPostActorInfo FromClient(SocialPostActorInfo info)
	{
		if (info != null)
		{
			SPSocialPostActorInfo sPSocialPostActorInfo = new SPSocialPostActorInfo();
			sPSocialPostActorInfo.Indexes = info.Indexes;
			sPSocialPostActorInfo.TotalCount = info.TotalCount;
			sPSocialPostActorInfo.IncludesCurrentUser = info.IncludesCurrentUser;
			return sPSocialPostActorInfo;
		}
		return null;
	}
}
