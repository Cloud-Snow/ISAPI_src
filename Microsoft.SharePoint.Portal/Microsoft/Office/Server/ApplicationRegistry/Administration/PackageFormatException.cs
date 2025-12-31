using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>This exception is thrown if there is an error in the XML of the package.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PackageFormatException : Exception
{
	private ParseContext context;

	/// <summary>Represents the parse context.</summary>
	public ParseContext ParseContext => context;

	public PackageFormatException()
	{
	}

	/// <param name="context"></param>
	public PackageFormatException(ParseContext context)
	{
		this.context = context;
	}

	/// <param name="message"></param>
	public PackageFormatException(string message)
		: base(message)
	{
	}

	/// <param name="message"></param>
	/// <param name="context"></param>
	public PackageFormatException(string message, ParseContext context)
		: base(message)
	{
		this.context = context;
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public PackageFormatException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	/// <param name="context"></param>
	public PackageFormatException(string message, Exception inner, ParseContext context)
		: base(message, inner)
	{
		this.context = context;
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected PackageFormatException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		this.context = (ParseContext)info.GetValue("context", typeof(ParseContext));
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info.AddValue("context", this.context);
	}

	public override string ToString()
	{
		string text = "There was a fatal error when loading the metadata package: " + Message + "\n";
		if (context != null)
		{
			text += "Other warnings/errors up to this point:\n";
			string[] errors = context.Errors;
			foreach (string text2 in errors)
			{
				text = text + text2 + "\n";
			}
			text += "\n";
		}
		text = text + "\nStack Trace:\n" + StackTrace + "\n";
		if (base.InnerException != null)
		{
			text += "\n------------------------\n";
			text += "Inner Exception: \n";
			text = text + base.InnerException.ToString() + "\n";
		}
		return text;
	}
}
