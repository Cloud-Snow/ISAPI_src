using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the operand content of an audience rule.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AudienceLeftContent
{
	private string m_Name;

	private string m_DisplayName;

	private string m_DataType;

	private string m_DataTypeName;

	private int m_DataLength;

	private bool m_bProperty;

	private bool m_IsPerson;

	private bool m_IsTaxonomic;

	/// <summary>Gets the name of the operand portion of the audience rule, such as the name of a property in the user profile.</summary>
	/// <returns>String that represents the name of the operand portion of the audience rule, such as the name of a property in the user profile.</returns>
	public string Name => m_Name;

	/// <summary>Gets the user-friendly name of the content data type.</summary>
	/// <returns>String that contains the user-friendly name of the content data type.</returns>
	public string DataTypeName => m_DataTypeName;

	/// <summary>Gets the display name for the operand portion of the audience rule as it appears in the user interface (UI).</summary>
	/// <returns>String that indicates the display name for the operand portion of the audience rule as it appears in the UI.</returns>
	public string DisplayName => m_DisplayName;

	/// <summary>Gets the data type of the content in the user profile.</summary>
	/// <returns>String that gets the data type of the content in the user profile.</returns>
	public string DataType => m_DataType;

	/// <summary>Gets the length for the display name for the operand portion of the audience rule.</summary>
	/// <returns>Int32 that gets the length of the operand portion of the rule.</returns>
	public int DataLength => m_DataLength;

	/// <summary>Gets a flag that indicates whether content for the operator portion of the audience rule is from the user profile or an alternate source.</summary>
	/// <returns>A Boolean value. true if the content is from the user profile; otherwise, false.</returns>
	public bool bProperty => m_bProperty;

	internal bool IsPerson => m_IsPerson;

	internal bool IsTaxonomic => m_IsTaxonomic;

	internal AudienceLeftContent(string name, string DatatypeName, string DisplayName, string DataType, int DataTypeLegnth, bool bProperty, bool IsPerson, bool IsTaxonomic)
	{
		m_Name = name;
		m_DataTypeName = DatatypeName.Trim();
		m_DisplayName = DisplayName;
		m_DataType = DataType.Trim();
		m_DataLength = DataTypeLegnth;
		m_bProperty = bProperty;
		m_IsPerson = IsPerson;
		m_IsTaxonomic = IsTaxonomic;
	}
}
