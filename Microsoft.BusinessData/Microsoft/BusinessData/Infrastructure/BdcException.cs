using System;
using System.Globalization;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security;
using System.Security.Permissions;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Specifies the generic exception that is thrown when a problem occurs.</summary>
[Serializable]
public class BdcException : Exception
{
	private bool hasExplicitMessage = true;

	private bool isRetriable;

	private IExceptionHelper exceptionHelper = new NullExceptionHelper();

	private static object lockObj = new object();

	private static PermissionSet permissionSet;

	private string internalMessage;

	private string serverStackTrace;

	/// <summary>Gets the state of the Business Data Catalog exception.</summary>
	/// <returns>The state of the Business Data Catalog exception.</returns>
	public virtual BdcExceptionState State
	{
		get
		{
			BdcExceptionState bdcExceptionState = new BdcExceptionState();
			FillState(bdcExceptionState);
			return bdcExceptionState;
		}
	}

	/// <summary>Determines whether the exception has an explicit message.</summary>
	/// <returns>true if it has an explicit message; otherwise, false.</returns>
	public bool HasExplicitMessage => hasExplicitMessage;

	/// <summary>Represents the exception helper that assists with localization.</summary>
	/// <returns>The exception helper.</returns>
	public virtual IExceptionHelper ExceptionHelper
	{
		get
		{
			return exceptionHelper;
		}
		set
		{
			exceptionHelper = value;
		}
	}

	/// <summary>Represents a server stack trace.</summary>
	/// <returns>The server stack trace string.</returns>
	public string ServerStackTrace
	{
		get
		{
			return serverStackTrace;
		}
		set
		{
			serverStackTrace = value;
		}
	}

	/// <summary>Gets the exception message.</summary>
	/// <returns>The message string.</returns>
	public override string Message
	{
		get
		{
			if (!HasExplicitMessage && ExceptionHelper != null)
			{
				return string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.BdcException));
			}
			if (internalMessage != null)
			{
				return internalMessage;
			}
			return base.Message;
		}
	}

	/// <summary>Determines whether it is safe to retry the operation that caused the exception.</summary>
	/// <returns>true if it is safe to automatically retry the operation; otherwise, false.</returns>
	public virtual bool IsRetriable
	{
		get
		{
			return isRetriable;
		}
		set
		{
			isRetriable = value;
		}
	}

	/// <summary>Constructs a new instance of the class.</summary>
	public BdcException()
	{
		SetHResultOfException();
	}

	internal BdcException(BdcExceptionState state)
		: base(state.Message)
	{
		hasExplicitMessage = !string.IsNullOrEmpty(state.Message);
		serverStackTrace = state.ServerStackTrace;
		SetHResultOfException();
	}

	/// <summary>Constructs a new instance of the class with an exception helper.</summary>
	/// <param name="exceptionHelper">The exception helper that assists with localization.</param>
	public BdcException(IExceptionHelper exceptionHelper)
	{
		hasExplicitMessage = false;
		this.exceptionHelper = exceptionHelper;
		SetHResultOfException();
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public BdcException(string message)
		: base(message)
	{
		if (message == null || message.Length == 0)
		{
			hasExplicitMessage = false;
		}
		SetHResultOfException();
	}

	/// <summary>Constructs a new instance of the class by using a message and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="exceptionHelper">The exception helper that assists with localization.</param>
	public BdcException(string message, IExceptionHelper exceptionHelper)
		: base(message)
	{
		this.exceptionHelper = exceptionHelper;
		if (message == null || message.Length == 0)
		{
			hasExplicitMessage = false;
		}
		SetHResultOfException();
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public BdcException(string message, Exception inner)
		: base(message, inner)
	{
		if (message == null || message.Length == 0)
		{
			hasExplicitMessage = false;
		}
		SetHResultOfException();
	}

	/// <summary>Constructs a new instance of the class by using a message, the inner exception, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="exceptionHelper">The exception helper that assists with localization.</param>
	public BdcException(string message, Exception inner, IExceptionHelper exceptionHelper)
		: base(message, inner)
	{
		this.exceptionHelper = exceptionHelper;
		if (message == null || message.Length == 0)
		{
			hasExplicitMessage = false;
		}
		SetHResultOfException();
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected BdcException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			hasExplicitMessage = info.GetBoolean("metadataMessageId");
			isRetriable = info.GetBoolean("isRetriable");
			string text = info.GetString("exceptionHelper");
			if (!string.IsNullOrEmpty(text))
			{
				if (BdcException.permissionSet == null)
				{
					lock (lockObj)
					{
						if (BdcException.permissionSet == null)
						{
							ReflectionPermission perm = new ReflectionPermission(ReflectionPermissionFlag.TypeInformation | ReflectionPermissionFlag.MemberAccess | ReflectionPermissionFlag.RestrictedMemberAccess);
							SecurityPermission perm2 = new SecurityPermission(SecurityPermissionFlag.ControlEvidence | SecurityPermissionFlag.ControlPolicy);
							PermissionSet permissionSet = new PermissionSet(PermissionState.None);
							permissionSet.AddPermission(perm);
							permissionSet.AddPermission(perm2);
							BdcException.permissionSet = permissionSet;
						}
					}
				}
				BdcException.permissionSet.Assert();
				try
				{
					Type type = Type.GetType(text);
					if (type != null)
					{
						PropertyInfo property = type.GetProperty("Instance", BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic, null, typeof(IExceptionHelper), Type.EmptyTypes, null);
						if (property != null)
						{
							exceptionHelper = (IExceptionHelper)property.GetValue(null, null);
						}
						else
						{
							if (!typeof(IExceptionHelper).IsAssignableFrom(type))
							{
								throw new InvalidProgramException();
							}
							exceptionHelper = Activator.CreateInstance(type, nonPublic: true) as IExceptionHelper;
						}
					}
					else
					{
						exceptionHelper = new NullExceptionHelper();
					}
				}
				catch
				{
					throw;
				}
				finally
				{
					CodeAccessPermission.RevertAssert();
				}
			}
			internalMessage = (string)info.GetValue("_internalMessage", typeof(string));
			if (internalMessage.Length == 0)
			{
				internalMessage = null;
			}
		}
		SetHResultOfException();
	}

	/// <summary>Returns the exception object data.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info != null)
		{
			info.AddValue("metadataMessageId", hasExplicitMessage);
			info.AddValue("isRetriable", isRetriable);
			info.AddValue("exceptionHelper", (exceptionHelper == null) ? string.Empty : exceptionHelper.GetType().AssemblyQualifiedName);
			string message = Message;
			info.AddValue("_internalMessage", (message != null) ? message : string.Empty);
		}
	}

	internal virtual void SetHResultOfException()
	{
		base.HResult = -2147221251;
	}

	/// <summary>Provides the state of the exception.</summary>
	/// <param name="state">The Business Data Catalog exception state.</param>
	protected virtual void FillState(BdcExceptionState state)
	{
		state.Message = Message;
		state.ServerStackTrace = StackTrace;
		state.InnerExceptionToStringed = ((base.InnerException != null) ? base.InnerException.ToString() : null);
		state.InnerExceptionTypeFullName = ((base.InnerException != null) ? base.InnerException.GetType().FullName : null);
	}

	[FileIOPermission(SecurityAction.Assert, Unrestricted = true)]
	public override string ToString()
	{
		return base.ToString();
	}
}
