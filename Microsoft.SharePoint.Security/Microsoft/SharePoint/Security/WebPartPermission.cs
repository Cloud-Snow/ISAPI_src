using System;
using System.Security;
using System.Security.Permissions;

namespace Microsoft.SharePoint.Security;

/// <summary>Represents a custom permission that controls the ability to access Web Part resources. </summary>
[Obsolete("Web Part permissions are obsolete and no longer required")]
[Serializable]
public sealed class WebPartPermission : CodeAccessPermission, IUnrestrictedPermission
{
	private bool _connections;

	/// <summary>Gets or sets a value that determines whether Web Part to Web Part connections are allowed. </summary>
	/// <returns>A Boolean value that is   true if Web Part to Web Part connections are allowed; otherwise, false.</returns>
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

	/// <summary>Determines whether the current instance of the permission has unrestricted access. </summary>
	/// <returns>A Boolean value that is true if the current permission is unrestricted; otherwise, false.</returns>
	public bool IsUnrestricted()
	{
		return _connections;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Security.WebPartPermission" /> class.</summary>
	/// <param name="state">One of the System.Security.Permissions.PermissionState values.</param>
	public WebPartPermission(PermissionState state)
	{
		if (PermissionState.Unrestricted == state)
		{
			_connections = true;
		}
	}

	/// <summary>Creates and returns an identical copy of the current permission object. </summary>
	/// <returns>System.Security.IPermission A copy of the current permission object.</returns>
	public override IPermission Copy()
	{
		WebPartPermission webPartPermission = new WebPartPermission(PermissionState.None);
		webPartPermission._connections = _connections;
		return webPartPermission;
	}

	/// <summary>Returns the logical intersection of two WebPartPermission instances.</summary>
	/// <returns>System.Security.IPermission A new WebPartPermission that represents the intersection of the current instance and the <paramref name="target" /> parameter. If the intersection is empty, the method returns a null reference (Nothing in Visual Basic).</returns>
	/// <param name="target">The WebPartPermission to intersect with the current instance.</param>
	public override IPermission Intersect(IPermission target)
	{
		try
		{
			if (target == null)
			{
				return null;
			}
			WebPartPermission webPartPermission = (WebPartPermission)target;
			WebPartPermission webPartPermission2 = new WebPartPermission(PermissionState.None);
			webPartPermission2._connections = _connections && webPartPermission._connections;
			if (webPartPermission2._connections)
			{
				return webPartPermission2;
			}
			return null;
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
	}

	/// <summary>Creates a permission that is the union of the current permission and the specified permission. </summary>
	/// <returns>System.Security.IPermission A new permission that represents the union of the current permission and the specified permission.</returns>
	/// <param name="target"></param>
	public override IPermission Union(IPermission target)
	{
		if (target == null)
		{
			return Copy();
		}
		try
		{
			WebPartPermission webPartPermission = (WebPartPermission)target;
			WebPartPermission webPartPermission2 = new WebPartPermission(PermissionState.None);
			webPartPermission2._connections = _connections || webPartPermission._connections;
			if (webPartPermission2._connections)
			{
				return webPartPermission2;
			}
			return null;
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
	}

	/// <summary>Determines whether the current permission is a subset of the specified permission. </summary>
	/// <returns>A Boolean value that is  true if the current permission is a subset of the specified permission; otherwise, false.</returns>
	/// <param name="target">A permission that is to be tested for the subset relationship. This permission must be of the same type as the current permission.</param>
	public override bool IsSubsetOf(IPermission target)
	{
		if (target == null)
		{
			return !_connections;
		}
		try
		{
			WebPartPermission webPartPermission = (WebPartPermission)target;
			if (_connections && !webPartPermission._connections)
			{
				return false;
			}
			return true;
		}
		catch (InvalidCastException)
		{
			throw new ArgumentException();
		}
	}

	/// <summary>Creates an XML encoding of the permission object and its current state. </summary>
	/// <returns>System.Security.SecurityElement An XML encoding of the permission object, including any state information.</returns>
	public override SecurityElement ToXml()
	{
		SecurityElement securityElement = new SecurityElement("IPermission");
		Type type = GetType();
		securityElement.AddAttribute("class", type.AssemblyQualifiedName);
		securityElement.AddAttribute("version", "1");
		if (_connections)
		{
			securityElement.AddAttribute("Connections", "True");
		}
		return securityElement;
	}

	/// <summary>Reconstructs a WebPartPermission from an XML encoding.</summary>
	/// <param name="securityElement">The XML encoding from which to reconstruct the WebPartPermission.</param>
	public override void FromXml(SecurityElement securityElement)
	{
		bool flag = false;
		_connections = false;
		SharePointPermission.ValidateElement(securityElement);
		string text = securityElement.Attribute("Unrestricted");
		if (text != null)
		{
			flag = Convert.ToBoolean(text);
			if (flag)
			{
				_connections = true;
			}
		}
		if (!flag)
		{
			text = securityElement.Attribute("Connections");
			if (text != null)
			{
				_connections = Convert.ToBoolean(text);
			}
		}
	}
}
