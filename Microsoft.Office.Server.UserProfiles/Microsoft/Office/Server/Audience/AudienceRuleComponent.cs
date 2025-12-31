using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents one rule in an audience.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AudienceRuleComponent
{
	private string m_LeftContent;

	private string m_Operator;

	private string m_RightContent;

	public string LeftContent
	{
		get
		{
			return m_LeftContent;
		}
		set
		{
			m_LeftContent = value;
		}
	}

	public string Operator
	{
		get
		{
			return m_Operator;
		}
		set
		{
			m_Operator = value;
		}
	}

	public string RightContent
	{
		get
		{
			return m_RightContent;
		}
		set
		{
			m_RightContent = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceRuleComponent" /> class.</summary>
	public AudienceRuleComponent()
	{
		m_LeftContent = null;
		m_Operator = null;
		m_RightContent = null;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceRuleComponent" /> class with the operand, operator, and value for an audience rule.</summary>
	/// <param name="leftContent">The operand portion of the audience rule.</param>
	/// <param name="ruleOperator">The operator for the audience rule.</param>
	/// <param name="rightContent">The value portion of the audience rule.</param>
	public AudienceRuleComponent(string leftContent, string ruleOperator, string rightContent)
	{
		m_LeftContent = leftContent;
		m_Operator = ruleOperator;
		m_RightContent = rightContent;
	}
}
