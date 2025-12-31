using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>A View denotes the schema, or the set of fields contained by an Entity Instance. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class View
{
	private TypeDescriptor rootTypeDescriptor;

	/// <summary>Gets the name of this view.</summary>
	/// <returns>The name of this view.</returns>
	public string Name => rootTypeDescriptor.Name + ":" + rootTypeDescriptor.Parameter.Method.Name;

	/// <summary>Gets the fields contained by this view of the entity.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.TypeDescriptorCollection" /> object representing the fields contained by this view of the entity.</returns>
	public TypeDescriptorCollection Fields => rootTypeDescriptor.ChildTypeDescriptors;

	/// <param name="rootTypeDescriptor">The root TypeDescriptor object of the return parameter of the method.</param>
	public View(TypeDescriptor rootTypeDescriptor)
	{
		if (rootTypeDescriptor == null)
		{
			throw new ArgumentNullException("rootTypeDescriptor");
		}
		if (rootTypeDescriptor.IsCollection)
		{
			IList<TypeDescriptor> list = new List<TypeDescriptor>(rootTypeDescriptor.ChildTypeDescriptors);
			if (list.Count != 1)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_View_csI0), new object[1] { rootTypeDescriptor.Id }), rootTypeDescriptor.Id, rootTypeDescriptor.Name, "IsCollection", typeof(TypeDescriptor));
			}
			this.rootTypeDescriptor = list[0];
		}
		else
		{
			this.rootTypeDescriptor = rootTypeDescriptor;
		}
	}
}
