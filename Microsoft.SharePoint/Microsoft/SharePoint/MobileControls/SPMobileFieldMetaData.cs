using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Provides two crucial properties <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileFieldMetaData.DisplayName" />, and <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileFieldMetaData.InternalName" />, that needed by all field-rendering controls on mobile pages in Windows SharePoint Services 3.0.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileFieldMetaData : SPMobileComponent
{
	private string m_InternalName;

	private string m_DisplayName;

	/// <summary>Gets an internal name for the field rendering control. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents an internal name of the field-rendering <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldMetaData" /> object.</returns>
	public virtual string InternalName
	{
		get
		{
			if (m_InternalName == null && Field != null)
			{
				m_InternalName = Field.InternalName;
			}
			return m_InternalName;
		}
	}

	/// <summary>Gets a display name for the field. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the display name of the field that is rendered by the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldMetaData" />. </returns>
	public virtual string DisplayName
	{
		get
		{
			if (m_DisplayName == null && Field != null)
			{
				m_DisplayName = Field.Title;
			}
			return m_DisplayName;
		}
	}

	protected bool Required
	{
		get
		{
			if (Field == null)
			{
				throw new SPException(SPResource.GetString("FieldNotFound", base.FieldName));
			}
			return Field.Required;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldMetaData" /> class. </summary>
	public SPMobileFieldMetaData()
	{
	}
}
