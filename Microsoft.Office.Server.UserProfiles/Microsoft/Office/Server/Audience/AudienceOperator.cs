using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the definition of an audience operator. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AudienceOperator
{
	private string m_OperatorName;

	private string m_Operator;

	private bool m_bNotOperator;

	private bool m_bGroupOperator;

	/// <summary>Gets the display name for the audience operator that appears in the user interface (UI).</summary>
	/// <returns>A string that gets the display name for the audience operator.</returns>
	public string OperatorDisplayName
	{
		get
		{
			if (m_Operator.Equals(Microsoft.Office.Server.Audience.AudienceGlobal.BELONGSTODL_OPERATOR, StringComparison.OrdinalIgnoreCase))
			{
				return StringResourceManager.GetString("ProfileDBLoc_Audience_Member");
			}
			if (m_Operator.Equals(Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER_OPERATOR))
			{
				return StringResourceManager.GetString("ProfileDBLoc_Audience_ReportsUnder");
			}
			if (m_Operator.Equals(Microsoft.Office.Server.Audience.AudienceGlobal.CONTAINS_OPERATOR))
			{
				return StringResourceManager.GetString(m_bNotOperator ? "ProfileDBLoc_Audience_NotContains" : "ProfileDBLoc_Audience_Contains");
			}
			if (m_Operator.Equals(Microsoft.Office.Server.Audience.AudienceGlobal.GROUPOPERATOR_OR_DISPLAY))
			{
				return StringResourceManager.GetString("ProfileDBLoc_Audience_Or");
			}
			if (m_Operator.Equals(Microsoft.Office.Server.Audience.AudienceGlobal.GROUPOPERATOR_AND_DISPLAY))
			{
				return StringResourceManager.GetString("ProfileDBLoc_Audience_And");
			}
			return m_OperatorName;
		}
	}

	/// <summary>Gets the name of the operator portion of the audience rule.</summary>
	/// <returns>String that represents the operator name.</returns>
	public string OperatorName => m_OperatorName;

	internal string Operator => m_Operator;

	internal bool bNotOperator => m_bNotOperator;

	/// <summary>Gets a flag that indicates whether the operator portion of the audience rule is a group operator or a "NOT" operator.</summary>
	/// <returns>A Boolean value. true if the operator is a group operator; false if the operator is a "NOT" operator.</returns>
	public bool bGroupOperator => m_bGroupOperator;

	internal AudienceOperator(string OperatorName, string Operator, bool bNotOperator, bool bGroupOperator)
	{
		m_OperatorName = OperatorName;
		m_Operator = Operator;
		m_bNotOperator = bNotOperator;
		m_bGroupOperator = bGroupOperator;
	}
}
