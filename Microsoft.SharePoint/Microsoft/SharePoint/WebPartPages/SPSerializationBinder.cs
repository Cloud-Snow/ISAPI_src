using System;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.WebPartPages;

internal class SPSerializationBinder : SPSerializationBinderBase
{
	private SafeControls m_safeControls;

	private bool m_isAppWeb;

	internal SPSerializationBinder(SPWebPartManager manager)
	{
		if (!manager.DisableSafeControlsCheck)
		{
			SPWeb web = manager.Web;
			m_safeControls = web.SafeControls;
			m_isAppWeb = web.IsAppWeb;
		}
	}

	protected override void IsAllowedType(Type type)
	{
		if (null != type && m_safeControls != null && !type.IsEnum && !m_safeControls.IsSafeControl(m_isAppWeb, type, out var unsafeErrorMessage))
		{
			if (!base.ControlCompatMode)
			{
				ULS.SendTraceTag(3981590u, ULSCat.msoulscat_WSS_WebParts, ULSTraceLevel.High, "Allowing ControlCompatMode=false object in ObjectFormatter. Type = {0}", type.AssemblyQualifiedName);
				throw new SafeControls.UnsafeControlException(SPResource.GetString("UnsafeControlPageParserFilterError", type.FullName, (unsafeErrorMessage == null) ? string.Empty : unsafeErrorMessage));
			}
			ULS.SendTraceTag(3981589u, ULSCat.msoulscat_WSS_WebParts, ULSTraceLevel.High, "Allowing ControlCompatMode=true object in ObjectFormatter. Type = {0}", type.AssemblyQualifiedName);
		}
	}
}
