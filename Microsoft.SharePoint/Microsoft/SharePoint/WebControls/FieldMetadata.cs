using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Provides core rendering metadata applicable to all fields in Windows SharePoint Services 3.0. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FieldMetadata : FormComponent
{
	private string m_fieldName;

	private SPField m_fld;

	private int m_displaySize;

	/// <summary>Gets or sets a name for the field.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the field.</returns>
	public string FieldName
	{
		get
		{
			if (string.IsNullOrEmpty(m_fieldName))
			{
				Control parentTemplateBasedControl = TemplateBasedControl.GetParentTemplateBasedControl(this);
				while (parentTemplateBasedControl != null && !(parentTemplateBasedControl is FieldMetadata) && !(parentTemplateBasedControl is TemplateContainer))
				{
					parentTemplateBasedControl = TemplateBasedControl.GetParentTemplateBasedControl(parentTemplateBasedControl);
				}
				if (parentTemplateBasedControl is FieldMetadata)
				{
					m_fieldName = ((FieldMetadata)parentTemplateBasedControl).FieldName;
				}
				else if (parentTemplateBasedControl is TemplateContainer)
				{
					m_fieldName = ((TemplateContainer)parentTemplateBasedControl).FieldName;
				}
			}
			return m_fieldName;
		}
		set
		{
			m_fieldName = value;
		}
	}

	/// <summary>Gets the underlying <see cref="T:Microsoft.SharePoint.SPField" /> object that is rendered by the <see cref="T:Microsoft.SharePoint.WebControls.FieldMetadata" /> object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPField" /> object that represents the field that the <see cref="T:Microsoft.SharePoint.WebControls.FieldMetadata" /> is rendering.</returns>
	public virtual SPField Field
	{
		get
		{
			if (m_fld != null)
			{
				return m_fld;
			}
			string fieldName = FieldName;
			if (fieldName == null || base.Fields == null)
			{
				return null;
			}
			m_fld = base.Fields.GetFieldByInternalName(fieldName, bThrowException: false);
			if (m_fld == null && base.Item != null)
			{
				m_fld = base.Item.Fields.GetFieldByInternalName(fieldName, bThrowException: false);
			}
			if (m_fld == null)
			{
				m_fld = base.Fields.GetFieldByDisplayName(fieldName, bThrowException: false);
			}
			if (m_fld == null && base.Item != null)
			{
				m_fld = base.Item.Fields.GetFieldByDisplayName(fieldName, bThrowException: false);
			}
			if (m_fld == null)
			{
				try
				{
					Guid guid = Guid.Empty;
					if (SPUtility.TryParseGuid(fieldName, out guid))
					{
						m_fld = base.Fields.GetFieldById(guid, bThrowException: false);
						if (m_fld == null && base.Item != null)
						{
							m_fld = base.Item.Fields.GetFieldById(guid, bThrowException: false);
						}
					}
				}
				catch (ArgumentNullException)
				{
				}
				catch (FormatException)
				{
				}
				catch (OverflowException)
				{
				}
			}
			return m_fld;
		}
	}

	internal bool BaseVisible => base.Visible;

	/// <summary>Gets or sets a value that indicates whether the field is visible.</summary>
	/// <returns>true if the field is visible; otherwise, false.</returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (Field != null)
			{
				return base.Visible;
			}
			return false;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Gets or sets the maximum number of characters to display when rendering the field. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the maximum number of characters (of the value of the field) that should be displayed. </returns>
	public virtual int DisplaySize
	{
		get
		{
			if (m_displaySize == 0 && Parent != null)
			{
				if (Parent is FieldMetadata)
				{
					m_displaySize = ((FieldMetadata)Parent).DisplaySize;
				}
				else if (Parent.Parent is FieldMetadata)
				{
					m_displaySize = ((FieldMetadata)Parent.Parent).DisplaySize;
				}
				if (m_displaySize == 0 && Field != null && !string.IsNullOrEmpty(Field.DisplaySize))
				{
					try
					{
						m_displaySize = Convert.ToInt32(Field.DisplaySize, CultureInfo.InvariantCulture);
					}
					catch (FormatException)
					{
						throw new SPException(SPResource.GetString("InvalidDisplaySize", Field.Title));
					}
				}
			}
			return m_displaySize;
		}
		set
		{
			m_displaySize = value;
		}
	}

	public override bool ComponentRequiresPostback => false;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FieldMetadata" /> class.</summary>
	public FieldMetadata()
	{
	}
}
