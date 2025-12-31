using System;
using System.ComponentModel;
using System.IO;
using Microsoft.SharePoint.Packaging;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppInstance", ServerTypeId = "{211a55df-058b-4917-ac93-2b5e08b1a9fd}")]
public sealed class AppInstance : ClientObject
{
	[Remote]
	public string AppPrincipalId
	{
		get
		{
			CheckUninitializedProperty("AppPrincipalId");
			return (string)base.ObjectData.Properties["AppPrincipalId"];
		}
	}

	[Remote]
	public string AppWebFullUrl
	{
		get
		{
			CheckUninitializedProperty("AppWebFullUrl");
			return (string)base.ObjectData.Properties["AppWebFullUrl"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string ImageFallbackUrl
	{
		get
		{
			CheckUninitializedProperty("ImageFallbackUrl");
			return (string)base.ObjectData.Properties["ImageFallbackUrl"];
		}
	}

	[Remote]
	public string ImageUrl
	{
		get
		{
			CheckUninitializedProperty("ImageUrl");
			return (string)base.ObjectData.Properties["ImageUrl"];
		}
	}

	[Remote]
	public bool InError
	{
		get
		{
			CheckUninitializedProperty("InError");
			return (bool)base.ObjectData.Properties["InError"];
		}
	}

	[Remote]
	public string StartPage
	{
		get
		{
			CheckUninitializedProperty("StartPage");
			return (string)base.ObjectData.Properties["StartPage"];
		}
	}

	[Remote]
	public byte[] PackageFingerprint
	{
		get
		{
			CheckUninitializedProperty("PackageFingerprint");
			return (byte[])base.ObjectData.Properties["PackageFingerprint"];
		}
	}

	[Remote]
	public Guid ProductId
	{
		get
		{
			CheckUninitializedProperty("ProductId");
			return (Guid)base.ObjectData.Properties["ProductId"];
		}
	}

	[Remote]
	public string RemoteAppUrl
	{
		get
		{
			CheckUninitializedProperty("RemoteAppUrl");
			return (string)base.ObjectData.Properties["RemoteAppUrl"];
		}
	}

	[Remote]
	public string SettingsPageUrl
	{
		get
		{
			CheckUninitializedProperty("SettingsPageUrl");
			return (string)base.ObjectData.Properties["SettingsPageUrl"];
		}
	}

	[Remote]
	public Guid SiteId
	{
		get
		{
			CheckUninitializedProperty("SiteId");
			return (Guid)base.ObjectData.Properties["SiteId"];
		}
	}

	[Remote]
	public AppInstanceStatus Status
	{
		get
		{
			CheckUninitializedProperty("Status");
			return (AppInstanceStatus)base.ObjectData.Properties["Status"];
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
	}

	[Remote]
	public Guid WebId
	{
		get
		{
			CheckUninitializedProperty("WebId");
			return (Guid)base.ObjectData.Properties["WebId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppInstance(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AppPrincipalId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppPrincipalId"] = reader.ReadString();
			break;
		case "AppWebFullUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppWebFullUrl"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ImageFallbackUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImageFallbackUrl"] = reader.ReadString();
			break;
		case "ImageUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImageUrl"] = reader.ReadString();
			break;
		case "InError":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InError"] = reader.ReadBoolean();
			break;
		case "StartPage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StartPage"] = reader.ReadString();
			break;
		case "PackageFingerprint":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PackageFingerprint"] = reader.ReadByteArray();
			break;
		case "ProductId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProductId"] = reader.ReadGuid();
			break;
		case "RemoteAppUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RemoteAppUrl"] = reader.ReadString();
			break;
		case "SettingsPageUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SettingsPageUrl"] = reader.ReadString();
			break;
		case "SiteId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SiteId"] = reader.ReadGuid();
			break;
		case "Status":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Status"] = reader.ReadEnum<AppInstanceStatus>();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "WebId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientObjectList<AppInstanceErrorDetails> GetErrorDetails()
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<AppInstanceErrorDetails>(context, new ObjectPathMethod(context, base.Path, "GetErrorDetails", null));
	}

	[Remote]
	public ClientResult<Guid> Uninstall()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Uninstall", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void Upgrade(Stream appPackageStream)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Upgrade", new object[1] { appPackageStream });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<bool> CancelAllJobs()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CancelAllJobs", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Guid> Install()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Install", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Guid> Recycle()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Recycle", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<Guid> Restore()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Restore", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public App GetPreviousAppVersion()
	{
		ClientRuntimeContext context = base.Context;
		return new App(context, new ObjectPathMethod(context, base.Path, "GetPreviousAppVersion", null));
	}

	[Remote]
	public void RetryAllJobs()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RetryAllJobs", null);
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<string> RetrieveAppDatabaseConnectionString(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{211a55df-058b-4917-ac93-2b5e08b1a9fd}", "RetrieveAppDatabaseConnectionString", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static AppIconInfo GetAppIcon(ClientRuntimeContext context, Web hostWeb, Guid appinstanceId, byte[] packageFingerprint)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppIconInfo(context, new ObjectPathStaticMethod(context, "{211a55df-058b-4917-ac93-2b5e08b1a9fd}", "GetAppIcon", new object[3] { hostWeb, appinstanceId, packageFingerprint }));
	}
}
