using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class DuplicatePortalUrlException : Exception
{
	private string m_Message;

	private Uri m_Url;

	private PortalZone m_Zone;

	/// <summary>Obsolete.</summary>
	/// <returns>The System.Uri used to create a PortalUrl instance.</returns>
	public Uri Url => m_Url;

	/// <summary>Obsolete.</summary>
	/// <returns>The Microsoft.SharePoint.Portal.Topology.PortalZone used to create an instance of PortalUrl.</returns>
	public PortalZone Zone => m_Zone;

	/// <summary>Obsolete.</summary>
	/// <returns>A string that contains the description of the error condition.</returns>
	public override string Message => m_Message;

	internal DuplicatePortalUrlException(PortalZone zone, Uri url, Exception innerException)
		: base(null, innerException)
	{
		if (null == url)
		{
			throw new ArgumentNullException("url");
		}
		m_Zone = zone;
		m_Url = url;
		m_Message = string.Format(CultureInfo.CurrentCulture, "Duplicate {0} zone url.", new object[1] { Enum.GetName(typeof(PortalZone), zone) });
	}
}
