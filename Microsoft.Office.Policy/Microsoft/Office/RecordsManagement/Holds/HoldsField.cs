using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.RecordsManagement.Holds;

/// <summary>This class and all its members are reserved for internal use.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class HoldsField : SPField
{
	/// <summary>Reserved for internal use.</summary>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new HoldsFieldControl();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="fields">Reserved for internal use.</param>
	/// <param name="fieldName">Reserved for internal use.</param>
	public HoldsField(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="fields">Reserved for internal use.</param>
	/// <param name="typeName">Reserved for internal use.</param>
	/// <param name="displayName">Reserved for internal use.</param>
	public HoldsField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}
}
