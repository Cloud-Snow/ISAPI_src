using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialActorInfo", ServerTypeId = "700A3260-5AFB-4CF9-B401-A8E1F2C89EFC", ValueObject = true)]
public class SPSocialActorInfo
{
	[ClientCallableProperty]
	public string Id { get; set; }

	[ClientCallableProperty]
	public SPSocialActorType ActorType { get; set; }

	[ClientCallableProperty]
	public string AccountName { get; set; }

	[ClientCallableProperty]
	public Uri ContentUri { get; set; }

	[ClientCallableProperty]
	public Guid TagGuid { get; set; }
}
