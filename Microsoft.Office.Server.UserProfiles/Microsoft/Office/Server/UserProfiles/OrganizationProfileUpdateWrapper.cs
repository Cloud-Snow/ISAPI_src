using System.Globalization;

namespace Microsoft.Office.Server.UserProfiles;

internal class OrganizationProfileUpdateWrapper : Microsoft.Office.Server.UserProfiles.ProfileUpdateWrapperBase
{
	internal OrganizationProfileUpdateWrapper(string profileName, long recordID)
		: base(profileName)
	{
		if (recordID >= 0)
		{
			m_xmlUpdateCommand.WriteStartElement("ORGANIZATION");
			m_xmlUpdateCommand.WriteAttributeString("RecordID", recordID.ToString(CultureInfo.InvariantCulture));
		}
	}

	internal new string GenerateXml()
	{
		if (!base.HasGeneratedString)
		{
			m_xmlUpdateCommand.WriteEndElement();
			base.GenerateXml();
		}
		return m_strUpdateCommand.ToString();
	}
}
