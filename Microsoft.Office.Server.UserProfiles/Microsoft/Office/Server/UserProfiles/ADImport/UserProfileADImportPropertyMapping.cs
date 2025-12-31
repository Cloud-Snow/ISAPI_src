using System;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class UserProfileADImportPropertyMapping
{
	private Guid m_dcId;

	private string m_adAttribute;

	private string m_profileProperty;

	private bool m_isConstantMapping;

	private string m_ConstantMappingValue;

	internal Guid DcId => m_dcId;

	internal string ADAttribute => m_adAttribute;

	internal string ProfileProperty => m_profileProperty;

	internal bool IsConstantMapping => m_isConstantMapping;

	internal string ConstantMappingValue => m_ConstantMappingValue;

	internal UserProfileADImportPropertyMapping(Guid dcId, string adAttribute, string profileProperty, bool isConstantMapping, string ConstantMappingValue)
	{
		m_isConstantMapping = isConstantMapping;
		if (isConstantMapping)
		{
			m_adAttribute = string.Empty;
			m_ConstantMappingValue = ConstantMappingValue;
		}
		else
		{
			m_adAttribute = adAttribute;
			m_ConstantMappingValue = string.Empty;
		}
		m_dcId = dcId;
		m_profileProperty = profileProperty;
	}
}
