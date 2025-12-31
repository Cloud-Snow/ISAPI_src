using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPResourceMeasureCollection : SPPersistedChildCollection<SPResourceMeasure>
{
	internal SPResourceMeasureCollection(SPPersistedObject parent)
		: base(parent)
	{
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPResourceMeasure" />.</returns>
	/// <param name="name"></param>
	public SPResourceMeasure Add(string name)
	{
		SPResourceMeasure sPResourceMeasure = new SPResourceMeasure(name, base.Parent);
		sPResourceMeasure.Update();
		Add(sPResourceMeasure);
		return sPResourceMeasure;
	}
}
