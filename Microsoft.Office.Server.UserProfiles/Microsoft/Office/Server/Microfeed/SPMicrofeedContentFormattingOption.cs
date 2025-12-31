using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedContentFormattingOptions", ServerTypeId = "280F67D3-E085-491B-8A37-FCB97716E5BE")]
[Obsolete("Internal use only", false)]
public enum SPMicrofeedContentFormattingOption
{
	ReplaceTemplateVariablesWithPlaceHolders,
	None,
	ReplaceTemplateVariablesWithValues,
	ReplaceTemplateVariablesWithValues_NoHrefs
}
