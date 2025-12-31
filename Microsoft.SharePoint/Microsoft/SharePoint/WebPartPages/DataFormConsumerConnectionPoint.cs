using System;
using System.Reflection;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents the Connection point that disables itself when the owning Web Part is not supposed to provide rows or to consume Web Part parameters.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public sealed class DataFormConsumerConnectionPoint : ConsumerConnectionPoint
{
	/// <param name="callbackMethod"></param>
	/// <param name="interfaceType"></param>
	/// <param name="controlType"></param>
	/// <param name="displayName"></param>
	/// <param name="id"></param>
	/// <param name="allowsMultipleConnections"></param>
	public DataFormConsumerConnectionPoint(MethodInfo callbackMethod, Type interfaceType, Type controlType, string displayName, string id, bool allowsMultipleConnections)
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
		if (base.InterfaceType == typeof(IWebPartParameters))
		{
			return dataFormWebPart.ShouldConsumeParameters();
		}
		return true;
	}
}
