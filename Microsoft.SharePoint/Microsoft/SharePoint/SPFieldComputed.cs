using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a computed field, which is a field that depends on another field for its contents.</summary>
[ClientCallableType(Name = "FieldComputed", ServerTypeId = "{379B8994-F0E7-4c74-A1E6-185EB8600C3C}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldComputed : SPField
{
	internal override bool ShowInVersionHistoryDefault => false;

	/// <summary>Gets or sets a Boolean value that specifies whether to allow lookup fields to display values from this computed field.</summary>
	/// <returns>true to allow lookup fields to display values from this computed field; otherwise, false.</returns>
	[ClientCallable]
	public bool EnableLookup
	{
		get
		{
			return GetFieldBoolValue("EnableLookup");
		}
		set
		{
			SetFieldBoolValue("EnableLookup", value);
		}
	}

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new ComputedField();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileComputedField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileComputedField();

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldComputed" /> class that is based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the computed field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldComputed(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldComputed" /> class that is based on the specified field collection, type, and display name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the computed field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.Computed.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the field.</param>
	public SPFieldComputed(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldComputed(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}
}
