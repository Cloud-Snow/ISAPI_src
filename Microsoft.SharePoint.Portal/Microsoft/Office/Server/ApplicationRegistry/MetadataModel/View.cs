using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>A View denotes the schema, or the set of fields contained by an Entity Instance.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class View
{
	private FieldCollection fields;

	private TypeDescriptor rootTypeDescriptor;

	/// <summary>Gets the name of this view.</summary>
	/// <returns>The name of the view.</returns>
	public string Name => rootTypeDescriptor.Name + ":" + rootTypeDescriptor.GetParameter().GetMethod().Name;

	/// <summary>Gets the fields contained by this view of the entity.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.FieldCollection" /> object.</returns>
	public FieldCollection Fields
	{
		get
		{
			if (fields == null)
			{
				TypeDescriptorCollection childTypeDescriptors = rootTypeDescriptor.GetChildTypeDescriptors();
				if (childTypeDescriptors.Count != 0)
				{
					fields = new FieldCollection(childTypeDescriptors.Count);
					foreach (TypeDescriptor item3 in childTypeDescriptors)
					{
						Field item = new Field(item3);
						fields.Add(item);
					}
				}
				else
				{
					fields = new FieldCollection(1);
					Field item2 = new Field(rootTypeDescriptor);
					fields.Add(item2);
				}
			}
			return fields;
		}
	}

	/// <param name="rootTypeDescriptor">The root <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.TypeDescriptor" /> object.</param>
	public View(TypeDescriptor rootTypeDescriptor)
	{
		if (rootTypeDescriptor == null)
		{
			throw new ArgumentNullException("rootTypeDescriptor");
		}
		if (rootTypeDescriptor.IsCollection)
		{
			TypeDescriptorCollection childTypeDescriptors = rootTypeDescriptor.GetChildTypeDescriptors();
			if (childTypeDescriptors.Count != 1)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_View_cs0), new object[1] { rootTypeDescriptor.Id }), rootTypeDescriptor, "IsCollection");
			}
			this.rootTypeDescriptor = childTypeDescriptors[0];
		}
		else
		{
			this.rootTypeDescriptor = rootTypeDescriptor;
		}
		fields = null;
	}
}
