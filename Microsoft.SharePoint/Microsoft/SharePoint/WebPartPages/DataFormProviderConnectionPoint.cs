using System;
using System.Reflection;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Disables itself when the owning Web Part should not provide rows.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public sealed class DataFormProviderConnectionPoint : ProviderConnectionPoint
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.DataFormProviderConnectionPoint" /> class.</summary>
	/// <param name="callbackMethod"></param>
	/// <param name="interfaceType"></param>
	/// <param name="controlType"></param>
	/// <param name="displayName">.</param>
	/// <param name="id">.</param>
	/// <param name="allowsMultipleConnections">.</param>
	public DataFormProviderConnectionPoint(MethodInfo callbackMethod, Type interfaceType, Type controlType, string displayName, string id, bool allowsMultipleConnections)
		: base(callbackMethod, interfaceType, controlType, displayName, id, allowsMultipleConnections)
	{
	}

	/// <param name="control"></param>
	public override bool GetEnabled(Control control)
	{
		if (!(control is DataFormWebPart dataFormWebPart))
		{
			return true;
		}
		if (base.InterfaceType == typeof(IWebPartRow))
		{
			return dataFormWebPart.ShouldProvideRows();
		}
		return true;
	}
}
