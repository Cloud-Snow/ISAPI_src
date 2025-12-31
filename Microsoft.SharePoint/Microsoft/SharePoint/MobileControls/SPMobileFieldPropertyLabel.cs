using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders the name of a property of the current field by using a child label control.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileFieldPropertyLabel : SPMobileFieldProperty
{
	private string m_FormatString = string.Empty;

	/// <summary>Gets or sets the format of the property's name.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the format of the property's name. The default is "{0}:". </returns>
	public string FormatString
	{
		get
		{
			return m_FormatString;
		}
		set
		{
			m_FormatString = value;
		}
	}

	/// <summary>Gets the friendly name of the property.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the public name of the property.</returns>
	public override string DisplayName
	{
		get
		{
			if (string.IsNullOrEmpty(FormatString))
			{
				return string.Empty;
			}
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string text = base.DisplayName;
			if (Field is SPFieldLookup { IsDependentLookup: not false })
			{
				int num = 2;
				StringSplitOptions options = StringSplitOptions.RemoveEmptyEntries;
				string[] array = text.Split(new char[1] { ':' }, num, options);
				string format = SPResource.GetString("MobileDependentLookupFieldTitle");
				if (array.Length == num)
				{
					text = string.Format(invariantCulture, format, new object[2]
					{
						array[0],
						array[1]
					});
				}
			}
			return string.Format(invariantCulture, FormatString, new object[1] { text });
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldPropertyLabel" /> class. </summary>
	public SPMobileFieldPropertyLabel()
	{
	}
}
