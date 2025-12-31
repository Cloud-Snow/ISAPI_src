using System;

namespace Microsoft.Office.Server.Audience;

internal class ADImportElement
{
	internal Guid m_OrgleID;

	internal long m_OrgleQueryID;

	internal string m_RightContent;

	internal ADImportElement(Guid OrgleID, long OrgleQueryID, string RightContent)
	{
		m_OrgleID = OrgleID;
		m_OrgleQueryID = OrgleQueryID;
		m_RightContent = RightContent;
	}
}
