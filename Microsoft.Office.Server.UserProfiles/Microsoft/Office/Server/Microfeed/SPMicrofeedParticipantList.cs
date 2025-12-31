using System.Collections.Generic;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedParticipantList : Microsoft.Office.Server.Microfeed.SPFieldParticipantList
{
	internal SPMicrofeedParticipantList()
		: base(distinct: true, nocase: true)
	{
	}

	internal SPMicrofeedParticipantList(string pl)
		: base(pl, distinct: true, nocase: true)
	{
	}

	internal SPMicrofeedParticipantList(List<string> ls)
		: base(ls, distinct: true, nocase: true)
	{
	}
}
