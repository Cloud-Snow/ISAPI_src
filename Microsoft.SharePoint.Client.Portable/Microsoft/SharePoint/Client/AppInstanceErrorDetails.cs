using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppInstanceErrorDetails", ServerTypeId = "{e1ee83cd-b0a5-4f57-a10c-5bcc11eb1c69}")]
public class AppInstanceErrorDetails : ClientObject
{
	[Remote]
	public Guid CorrelationId
	{
		get
		{
			CheckUninitializedProperty("CorrelationId");
			return (Guid)base.ObjectData.Properties["CorrelationId"];
		}
		set
		{
			base.ObjectData.Properties["CorrelationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CorrelationId", value));
			}
		}
	}

	[Remote]
	public string ErrorDetail
	{
		get
		{
			CheckUninitializedProperty("ErrorDetail");
			return (string)base.ObjectData.Properties["ErrorDetail"];
		}
	}

	[Remote]
	public AppInstanceErrorType ErrorType
	{
		get
		{
			CheckUninitializedProperty("ErrorType");
			return (AppInstanceErrorType)base.ObjectData.Properties["ErrorType"];
		}
		set
		{
			base.ObjectData.Properties["ErrorType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ErrorType", value));
			}
		}
	}

	[Remote]
	public string ErrorTypeName
	{
		get
		{
			CheckUninitializedProperty("ErrorTypeName");
			return (string)base.ObjectData.Properties["ErrorTypeName"];
		}
	}

	[Remote]
	public string ExceptionMessage
	{
		get
		{
			CheckUninitializedProperty("ExceptionMessage");
			return (string)base.ObjectData.Properties["ExceptionMessage"];
		}
	}

	[Remote]
	public AppInstanceErrorSource Source
	{
		get
		{
			CheckUninitializedProperty("Source");
			return (AppInstanceErrorSource)base.ObjectData.Properties["Source"];
		}
		set
		{
			base.ObjectData.Properties["Source"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Source", value));
			}
		}
	}

	[Remote]
	public string SourceName
	{
		get
		{
			CheckUninitializedProperty("SourceName");
			return (string)base.ObjectData.Properties["SourceName"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppInstanceErrorDetails(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "CorrelationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CorrelationId"] = reader.ReadGuid();
			break;
		case "ErrorDetail":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorDetail"] = reader.ReadString();
			break;
		case "ErrorType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorType"] = reader.ReadEnum<AppInstanceErrorType>();
			break;
		case "ErrorTypeName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ErrorTypeName"] = reader.ReadString();
			break;
		case "ExceptionMessage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExceptionMessage"] = reader.ReadString();
			break;
		case "Source":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Source"] = reader.ReadEnum<AppInstanceErrorSource>();
			break;
		case "SourceName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SourceName"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
