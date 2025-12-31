using System;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;

internal sealed class DelveLink
{
	public const string DelveString = "Delve";

	public string PesronalizedDelveText { get; set; }

	public Uri DelvePersonPageLink { get; set; }
}
