using System;
using System.Security;
using System.Security.Permissions;

namespace Microsoft.SharePoint.Security;

/// <summary>Allows security actions for the WebPartPermission to be applied to code using declarative security. This class cannot be inherited. </summary>
[AttributeUsage(AttributeTargets.All, AllowMultiple = true)]
[Obsolete("Web Part permissions are obsolete and no longer required")]
[Serializable]
public sealed class WebPartPermissionAttribute : CodeAccessSecurityAttribute
{
	private bool _connections;

	/// <summary>Gets or sets a value indicating whether full (unrestricted) permission is declared to the resource protected by the attribute. </summary>
	/// <returns>A Boolean value that is true if full permission to the protected resource is declared; otherwise, false.</returns>
	public new bool Unrestricted
	{
		get
		{
			return _connections;
		}
		set
		{
			_connections = value;
		}
	}

	/// <summary>Gets or sets a value that determines whether Web Part to Web Part connections are allowed. </summary>
	/// <returns>A Boolean value that is true if Web Part to Web Part connections are allowed; otherwise, false.</returns>
	public bool Connections
	{
		get
		{
			return _connections;
		}
		set
		{
			_connections = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Security.WebPartPermissionAttribute" /> class With the specified SecurityAction. </summary>
	/// <param name="action">One of the SecurityAction values.</param>
	public WebPartPermissionAttribute(SecurityAction action)
		: base(action)
	{
	}

	/// <summary>Creates and returns a new WebPartPermission object.</summary>
	/// <returns>System.Security.IPermission A WebPartPermission that corresponds to this attribute.</returns>
	public override IPermission CreatePermission()
	{
		if (Unrestricted)
		{
			return new WebPartPermission(PermissionState.Unrestricted);
		}
		WebPartPermission webPartPermission = new WebPartPermission(PermissionState.None);
		webPartPermission.Connections = _connections;
		return webPartPermission;
	}
}
