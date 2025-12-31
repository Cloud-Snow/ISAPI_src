using System;
using System.Globalization;

namespace Microsoft.Office.Server.UserProfiles;

internal class UserProfileUpdateWrapper : Microsoft.Office.Server.UserProfiles.ProfileUpdateWrapperBase
{
	internal UserProfileUpdateWrapper(Guid guid, string NTAccount, byte creationType, string profileName)
		: base(profileName)
	{
		m_xmlUpdateCommand.WriteStartElement("USER");
		m_xmlUpdateCommand.WriteAttributeString("NewUser", creationType.ToString(CultureInfo.InvariantCulture));
		m_xmlUpdateCommand.WriteAttributeString("NTAccount", NTAccount);
		if (guid != Guid.Empty)
		{
			m_xmlUpdateCommand.WriteAttributeString("UserID", guid.ToString());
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
