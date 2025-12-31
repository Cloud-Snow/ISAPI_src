using System;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Specifies the exception that is thrown when the Business Data Catalog authorization subsystem detects an access attempt that is not valid.</summary>
[Serializable]
public sealed class AccessDeniedException : BdcException
{
	private string currentIdentity;

	private string securableObjectTypeName;

	private string securableObjectName;

	/// <summary>Gets the state of the Business Data Catalog exception.</summary>
	/// <returns>The state of the Business Data Catalog exception.</returns>
	public override BdcExceptionState State
	{
		get
		{
			AccessDeniedExceptionState accessDeniedExceptionState = new AccessDeniedExceptionState();
			FillState(accessDeniedExceptionState);
			return accessDeniedExceptionState;
		}
	}

	/// <summary>Gets a generic access-denied error message.</summary>
	/// <returns>The message string.</returns>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage && ExceptionHelper != null)
			{
				return ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.AccessDeniedException);
			}
			return base.Message;
		}
	}

	/// <summary>Gets the type of the object to which access was denied.</summary>
	/// <returns>The SecurableObjectType object.</returns>
	public Type SecurableObjectType => Type.GetType(securableObjectTypeName, throwOnError: true);

	/// <summary>Constructs a new instance of the class.</summary>
	public AccessDeniedException()
	{
	}

	internal AccessDeniedException(AccessDeniedExceptionState state)
		: base(state)
	{
		currentIdentity = state.CurrentIdentity;
		securableObjectTypeName = state.SecurableObjectTypeName;
		securableObjectName = state.SecurableObjectName;
	}

	public AccessDeniedException(Type securableObjectType, string securableObjectName, IExceptionHelper exh)
		: base(exh)
	{
		Initialize(securableObjectType, securableObjectName);
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public AccessDeniedException(string message)
		: base(message)
	{
	}

	public AccessDeniedException(string message, Type securableObjectType, string securableObjectName, IExceptionHelper exh)
		: base(message, exh)
	{
		Initialize(securableObjectType, securableObjectName);
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public AccessDeniedException(string message, Exception inner)
		: base(message, inner)
	{
	}

	public AccessDeniedException(string message, Exception inner, Type securableObjectType, string securableObjectName, IExceptionHelper exh)
		: base(message, inner, exh)
	{
		Initialize(securableObjectType, securableObjectName);
	}

	private AccessDeniedException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			currentIdentity = info.GetString("currentIdentity");
			securableObjectTypeName = info.GetString("securableObjectTypeName");
		}
	}

	/// <summary>Retrieves the object data.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info != null)
		{
			info.AddValue("currentIdentity", currentIdentity);
			info.AddValue("securableObjectTypeName", securableObjectTypeName);
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221252;
	}

	protected override void FillState(BdcExceptionState state)
	{
		base.FillState(state);
		AccessDeniedExceptionState accessDeniedExceptionState = state as AccessDeniedExceptionState;
		accessDeniedExceptionState.CurrentIdentity = currentIdentity;
		accessDeniedExceptionState.SecurableObjectName = securableObjectName;
		accessDeniedExceptionState.SecurableObjectTypeName = securableObjectTypeName;
	}

	/// <summary>Converts the exception object to a string.</summary>
	/// <returns>A string representing the object.</returns>
	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text;
			try
			{
				text = WindowsIdentity.GetCurrent().Name;
			}
			catch (ObjectDisposedException)
			{
				text = "<unavailable>";
			}
			string text2 = "Access Denied for User '" + currentIdentity + "', which may be an impersonation by '" + text + "'.\n";
			string text3 = text2;
			text2 = text3 + "Securable " + ((SecurableObjectType != null) ? SecurableObjectType.Name : " object ") + ((securableObjectName != null) ? (" with Name '" + securableObjectName + "' ") : "") + "denied access.";
			text2 = text2 + "\nStack Trace: " + StackTrace + "\n";
			if (base.InnerException != null)
			{
				text2 += "\nInner Exception: \n";
				text2 = text2 + base.InnerException.ToString() + "\n";
			}
			return text2;
		}
		return base.ToString();
	}

	private void Initialize(Type objectType, string objectName)
	{
		currentIdentity = Thread.CurrentPrincipal.Identity.Name;
		securableObjectTypeName = objectType.AssemblyQualifiedName;
		securableObjectName = objectName;
	}

	public static string FormatError(IAccessControlList acl, MemberInfo securableObjectType, string securableObjectName)
	{
		string name = Thread.CurrentPrincipal.Identity.Name;
		string text;
		try
		{
			text = GetCurrentWindowsUser();
		}
		catch (ObjectDisposedException)
		{
			text = "<unavailable>";
		}
		string text2 = "Access Denied for User '" + name + "', which may be an impersonation by '" + text + "'.\n";
		string text3 = text2;
		text2 = text3 + "Securable " + ((securableObjectType != null) ? securableObjectType.Name : " object ") + ((securableObjectName != null) ? (" with Name '" + securableObjectName + "' ") : "") + "has ACL that contains: \n";
		foreach (IAccessControlEntry item in acl)
		{
			string text4 = ((item.DisplayName == null) ? "<null>" : item.DisplayName);
			string text5 = text2;
			text2 = text5 + "    User '" + item.IdentityName + "' with Display Name '" + text4 + "' with Rights '" + item.Rights.ToString() + "'\n";
		}
		return text2;
	}

	[SecurityPermission(SecurityAction.Assert, ControlPrincipal = true)]
	private static string GetCurrentWindowsUser()
	{
		return WindowsIdentity.GetCurrent().Name;
	}
}
