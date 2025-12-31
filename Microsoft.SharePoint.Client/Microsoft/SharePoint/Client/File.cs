using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Net;
using Microsoft.SharePoint.Client.Utilities;
using Microsoft.SharePoint.Client.WebParts;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.File", ServerTypeId = "{df28be1e-74b5-4b21-b73a-2bbac0a23d8a}")]
public class File : ClientObject
{
	private enum SaveBinaryCheckMode
	{
		ETag,
		Overwrite
	}

	private const int UploadBufferSize = 1024;

	[Remote]
	public User Author
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Author", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Author"));
				base.ObjectData.ClientObjectProperties["Author"] = user;
			}
			return user;
		}
	}

	[Remote]
	public User CheckedOutByUser
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CheckedOutByUser", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "CheckedOutByUser"));
				base.ObjectData.ClientObjectProperties["CheckedOutByUser"] = user;
			}
			return user;
		}
	}

	[Remote]
	public string CheckInComment
	{
		get
		{
			CheckUninitializedProperty("CheckInComment");
			return (string)base.ObjectData.Properties["CheckInComment"];
		}
	}

	[Remote]
	public CheckOutType CheckOutType
	{
		get
		{
			CheckUninitializedProperty("CheckOutType");
			return (CheckOutType)base.ObjectData.Properties["CheckOutType"];
		}
	}

	[Remote]
	public string ContentTag
	{
		get
		{
			CheckUninitializedProperty("ContentTag");
			return (string)base.ObjectData.Properties["ContentTag"];
		}
	}

	[Remote]
	public CustomizedPageStatus CustomizedPageStatus
	{
		get
		{
			CheckUninitializedProperty("CustomizedPageStatus");
			return (CustomizedPageStatus)base.ObjectData.Properties["CustomizedPageStatus"];
		}
	}

	[Remote]
	public EffectiveInformationRightsManagementSettings EffectiveInformationRightsManagementSettings
	{
		get
		{
			EffectiveInformationRightsManagementSettings effectiveInformationRightsManagementSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("EffectiveInformationRightsManagementSettings", out var value))
			{
				effectiveInformationRightsManagementSettings = (EffectiveInformationRightsManagementSettings)value;
			}
			else
			{
				effectiveInformationRightsManagementSettings = new EffectiveInformationRightsManagementSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "EffectiveInformationRightsManagementSettings"));
				base.ObjectData.ClientObjectProperties["EffectiveInformationRightsManagementSettings"] = effectiveInformationRightsManagementSettings;
			}
			return effectiveInformationRightsManagementSettings;
		}
	}

	[Remote]
	public string ETag
	{
		get
		{
			CheckUninitializedProperty("ETag");
			return (string)base.ObjectData.Properties["ETag"];
		}
	}

	[Remote]
	public bool Exists
	{
		get
		{
			CheckUninitializedProperty("Exists");
			return (bool)base.ObjectData.Properties["Exists"];
		}
	}

	[Remote]
	public InformationRightsManagementFileSettings InformationRightsManagementSettings
	{
		get
		{
			InformationRightsManagementFileSettings informationRightsManagementFileSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("InformationRightsManagementSettings", out var value))
			{
				informationRightsManagementFileSettings = (InformationRightsManagementFileSettings)value;
			}
			else
			{
				informationRightsManagementFileSettings = new InformationRightsManagementFileSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "InformationRightsManagementSettings"));
				base.ObjectData.ClientObjectProperties["InformationRightsManagementSettings"] = informationRightsManagementFileSettings;
			}
			return informationRightsManagementFileSettings;
		}
	}

	[Remote]
	public bool IrmEnabled
	{
		get
		{
			CheckUninitializedProperty("IrmEnabled");
			return (bool)base.ObjectData.Properties["IrmEnabled"];
		}
		set
		{
			base.ObjectData.Properties["IrmEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IrmEnabled", value));
			}
		}
	}

	[Remote]
	public long Length
	{
		get
		{
			CheckUninitializedProperty("Length");
			return (long)base.ObjectData.Properties["Length"];
		}
	}

	[Remote]
	public FileLevel Level
	{
		get
		{
			CheckUninitializedProperty("Level");
			return (FileLevel)base.ObjectData.Properties["Level"];
		}
	}

	[Remote]
	public string LinkingUrl
	{
		get
		{
			CheckUninitializedProperty("LinkingUrl");
			return (string)base.ObjectData.Properties["LinkingUrl"];
		}
	}

	[Remote]
	public ListItem ListItemAllFields
	{
		get
		{
			ListItem listItem;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ListItemAllFields", out var value))
			{
				listItem = (ListItem)value;
			}
			else
			{
				listItem = new ListItem(base.Context, new ObjectPathProperty(base.Context, base.Path, "ListItemAllFields"));
				base.ObjectData.ClientObjectProperties["ListItemAllFields"] = listItem;
			}
			return listItem;
		}
	}

	[Remote]
	public User LockedByUser
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("LockedByUser", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "LockedByUser"));
				base.ObjectData.ClientObjectProperties["LockedByUser"] = user;
			}
			return user;
		}
	}

	[Remote]
	public int MajorVersion
	{
		get
		{
			CheckUninitializedProperty("MajorVersion");
			return (int)base.ObjectData.Properties["MajorVersion"];
		}
	}

	[Remote]
	public int MinorVersion
	{
		get
		{
			CheckUninitializedProperty("MinorVersion");
			return (int)base.ObjectData.Properties["MinorVersion"];
		}
	}

	[Remote]
	public User ModifiedBy
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ModifiedBy", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "ModifiedBy"));
				base.ObjectData.ClientObjectProperties["ModifiedBy"] = user;
			}
			return user;
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public PropertyValues Properties
	{
		get
		{
			PropertyValues propertyValues;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Properties", out var value))
			{
				propertyValues = (PropertyValues)value;
			}
			else
			{
				propertyValues = new PropertyValues(base.Context, new ObjectPathProperty(base.Context, base.Path, "Properties"));
				base.ObjectData.ClientObjectProperties["Properties"] = propertyValues;
			}
			return propertyValues;
		}
	}

	[Remote]
	public string ServerRelativeUrl
	{
		get
		{
			CheckUninitializedProperty("ServerRelativeUrl");
			return (string)base.ObjectData.Properties["ServerRelativeUrl"];
		}
	}

	[Remote]
	public DateTime TimeCreated
	{
		get
		{
			CheckUninitializedProperty("TimeCreated");
			return (DateTime)base.ObjectData.Properties["TimeCreated"];
		}
	}

	[Remote]
	public DateTime TimeLastModified
	{
		get
		{
			CheckUninitializedProperty("TimeLastModified");
			return (DateTime)base.ObjectData.Properties["TimeLastModified"];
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
	public int UIVersion
	{
		get
		{
			CheckUninitializedProperty("UIVersion");
			return (int)base.ObjectData.Properties["UIVersion"];
		}
	}

	[Remote]
	public string UIVersionLabel
	{
		get
		{
			CheckUninitializedProperty("UIVersionLabel");
			return (string)base.ObjectData.Properties["UIVersionLabel"];
		}
	}

	[Remote]
	public Guid UniqueId
	{
		get
		{
			CheckUninitializedProperty("UniqueId");
			return (Guid)base.ObjectData.Properties["UniqueId"];
		}
	}

	[Remote]
	public FileVersionCollection Versions
	{
		get
		{
			FileVersionCollection fileVersionCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Versions", out var value))
			{
				fileVersionCollection = (FileVersionCollection)value;
			}
			else
			{
				fileVersionCollection = new FileVersionCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Versions"));
				base.ObjectData.ClientObjectProperties["Versions"] = fileVersionCollection;
			}
			return fileVersionCollection;
		}
	}

	internal void InitFromCreationInformation(FileCreationInformation creation)
	{
		if (creation == null)
		{
			return;
		}
		base.ObjectData.Properties["Name"] = creation.Url;
		if (!string.IsNullOrEmpty(creation.Url))
		{
			if (creation.Url.EndsWith("/", StringComparison.Ordinal))
			{
				throw new ArgumentException();
			}
			int num = creation.Url.LastIndexOf('/');
			if (num >= 0 && num < creation.Url.Length)
			{
				string value = creation.Url.Substring(num + 1);
				base.ObjectData.Properties["Name"] = value;
			}
		}
	}

	private void CheckScope(PersonalizationScope scope)
	{
	}

	private static string MakeFullUrl(ClientContext context, string serverRelativeUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (serverRelativeUrl == null)
		{
			throw new ArgumentNullException("serverRelativeUrl");
		}
		if (!serverRelativeUrl.StartsWith("/"))
		{
			throw new ArgumentOutOfRangeException("serverRelativeUrl");
		}
		Uri baseUri = new Uri(context.Url);
		baseUri = new Uri(baseUri, serverRelativeUrl);
		return baseUri.AbsoluteUri;
	}

	public static FileInformation OpenBinaryDirect(ClientContext context, string serverRelativeUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.HasPendingRequest)
		{
			throw new ClientRequestException(Resources.GetString("NoDirectHttpRequest"));
		}
		string requestUrl = MakeFullUrl(context, serverRelativeUrl);
		WebRequestExecutor webRequestExecutor = context.WebRequestExecutorFactory.CreateWebRequestExecutor(context, requestUrl);
		webRequestExecutor.RequestHeaders[HttpRequestHeader.Translate] = "f";
		context.FireExecutingWebRequestEventInternal(new WebRequestEventArgs(webRequestExecutor));
		webRequestExecutor.GetRequestStream().Write(new byte[0], 0, 0);
		webRequestExecutor.RequestMethod = "GET";
		webRequestExecutor.Execute();
		if (webRequestExecutor.StatusCode != HttpStatusCode.OK)
		{
			throw new ClientRequestException(Resources.GetString("RequestUnexpectedResponseWithContentTypeAndStatus", webRequestExecutor.ResponseContentType, webRequestExecutor.StatusCode));
		}
		string etag = webRequestExecutor.ResponseHeaders["ETag"];
		Stream responseStream = webRequestExecutor.GetResponseStream();
		return new FileInformation(responseStream, etag);
	}

	public static void SaveBinaryDirect(ClientContext context, string serverRelativeUrl, Stream stream, bool overwriteIfExists)
	{
		SaveBinary(context, serverRelativeUrl, stream, null, overwriteIfExists, SaveBinaryCheckMode.Overwrite);
	}

	public static void SaveBinaryDirect(ClientContext context, string serverRelativeUrl, Stream stream, string etag)
	{
		SaveBinary(context, serverRelativeUrl, stream, etag, overwriteIfExists: false, SaveBinaryCheckMode.ETag);
	}

	private static void SaveBinary(ClientContext context, string serverRelativeUrl, Stream stream, string etag, bool overwriteIfExists, SaveBinaryCheckMode checkMode)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.HasPendingRequest)
		{
			throw new ClientRequestException(Resources.GetString("NoDirectHttpRequest"));
		}
		string requestUrl = MakeFullUrl(context, serverRelativeUrl);
		WebRequestExecutor webRequestExecutor = context.WebRequestExecutorFactory.CreateWebRequestExecutor(context, requestUrl);
		webRequestExecutor.RequestMethod = "PUT";
		if (checkMode == SaveBinaryCheckMode.ETag)
		{
			if (!string.IsNullOrEmpty(etag))
			{
				webRequestExecutor.RequestHeaders[HttpRequestHeader.IfMatch] = etag;
			}
		}
		else if (!overwriteIfExists)
		{
			webRequestExecutor.RequestHeaders[HttpRequestHeader.IfNoneMatch] = "*";
		}
		context.FireExecutingWebRequestEventInternal(new WebRequestEventArgs(webRequestExecutor));
		Stream requestStream = webRequestExecutor.GetRequestStream();
		byte[] buffer = new byte[1024];
		int num = 0;
		while ((num = stream.Read(buffer, 0, 1024)) > 0)
		{
			requestStream.Write(buffer, 0, num);
		}
		requestStream.Flush();
		requestStream.Close();
		try
		{
			webRequestExecutor.Execute();
			if (webRequestExecutor.StatusCode != HttpStatusCode.Created && webRequestExecutor.StatusCode != HttpStatusCode.OK)
			{
				throw new ClientRequestException(Resources.GetString("RequestUnexpectedResponseWithContentTypeAndStatus", webRequestExecutor.ResponseContentType, webRequestExecutor.StatusCode));
			}
		}
		catch (WebException ex)
		{
			if (ex.Response is HttpWebResponse { StatusCode: HttpStatusCode.PreconditionFailed })
			{
				if (checkMode == SaveBinaryCheckMode.ETag)
				{
					throw new ClientRequestException(Resources.GetString("ETagNotMatch"));
				}
				throw new ClientRequestException(Resources.GetString("FileAlreadyExists"));
			}
			throw;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public File(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Author":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Author", Author, reader);
			Author.FromJson(reader);
			break;
		case "CheckedOutByUser":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CheckedOutByUser", CheckedOutByUser, reader);
			CheckedOutByUser.FromJson(reader);
			break;
		case "CheckInComment":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CheckInComment"] = reader.ReadString();
			break;
		case "CheckOutType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CheckOutType"] = reader.ReadEnum<CheckOutType>();
			break;
		case "ContentTag":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentTag"] = reader.ReadString();
			break;
		case "CustomizedPageStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomizedPageStatus"] = reader.ReadEnum<CustomizedPageStatus>();
			break;
		case "EffectiveInformationRightsManagementSettings":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("EffectiveInformationRightsManagementSettings", EffectiveInformationRightsManagementSettings, reader);
			EffectiveInformationRightsManagementSettings.FromJson(reader);
			break;
		case "ETag":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ETag"] = reader.ReadString();
			break;
		case "Exists":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Exists"] = reader.ReadBoolean();
			break;
		case "InformationRightsManagementSettings":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("InformationRightsManagementSettings", InformationRightsManagementSettings, reader);
			InformationRightsManagementSettings.FromJson(reader);
			break;
		case "IrmEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IrmEnabled"] = reader.ReadBoolean();
			break;
		case "Length":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Length"] = reader.ReadInt64();
			break;
		case "Level":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Level"] = reader.ReadEnum<FileLevel>();
			break;
		case "LinkingUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LinkingUrl"] = reader.ReadString();
			break;
		case "ListItemAllFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ListItemAllFields", ListItemAllFields, reader);
			ListItemAllFields.FromJson(reader);
			break;
		case "LockedByUser":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LockedByUser", LockedByUser, reader);
			LockedByUser.FromJson(reader);
			break;
		case "MajorVersion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MajorVersion"] = reader.ReadInt32();
			break;
		case "MinorVersion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MinorVersion"] = reader.ReadInt32();
			break;
		case "ModifiedBy":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ModifiedBy", ModifiedBy, reader);
			ModifiedBy.FromJson(reader);
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Properties", Properties, reader);
			Properties.FromJson(reader);
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		case "TimeCreated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TimeCreated"] = reader.ReadDateTime();
			break;
		case "TimeLastModified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TimeLastModified"] = reader.ReadDateTime();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "UIVersion":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UIVersion"] = reader.ReadInt32();
			break;
		case "UIVersionLabel":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UIVersionLabel"] = reader.ReadString();
			break;
		case "UniqueId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UniqueId"] = reader.ReadGuid();
			break;
		case "Versions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Versions", Versions, reader);
			Versions.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public ClientResult<string> GetImagePreviewUrl(int width, int height, string clientType)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetImagePreviewUrl", new object[3] { width, height, clientType });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<long> StartUpload(Guid uploadId, Stream stream)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "StartUpload", new object[2] { uploadId, stream });
		context.AddQuery(clientAction);
		ClientResult<long> clientResult = new ClientResult<long>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<long> ContinueUpload(Guid uploadId, long fileOffset, Stream stream)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ContinueUpload", new object[3] { uploadId, fileOffset, stream });
		context.AddQuery(clientAction);
		ClientResult<long> clientResult = new ClientResult<long>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public File FinishUpload(Guid uploadId, long fileOffset, Stream stream)
	{
		ClientRuntimeContext context = base.Context;
		return new File(context, new ObjectPathMethod(context, base.Path, "FinishUpload", new object[3] { uploadId, fileOffset, stream }));
	}

	[Remote]
	public void CancelUpload(Guid uploadId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CancelUpload", new object[1] { uploadId });
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}

	[Remote]
	public ClientResult<Guid> Recycle()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Recycle", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveFromParentCollection();
		return clientResult;
	}

	[Remote]
	public ClientResult<Stream> ExecuteCobaltRequest(Stream inputStream)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ExecuteCobaltRequest", new object[1] { inputStream });
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void CheckOut()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CheckOut", null);
		context.AddQuery(query);
	}

	[Remote]
	public void UndoCheckOut()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UndoCheckOut", null);
		context.AddQuery(query);
	}

	[Remote]
	public void CheckIn(string comment, CheckinType checkInType)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && comment != null && comment.Length > 1023)
		{
			throw ClientUtility.CreateArgumentException("comment");
		}
		ClientAction query = new ClientActionInvokeMethod(this, "CheckIn", new object[2] { comment, checkInType });
		context.AddQuery(query);
	}

	[Remote]
	public void Publish(string comment)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && comment != null && comment.Length > 1023)
		{
			throw ClientUtility.CreateArgumentException("comment");
		}
		ClientAction query = new ClientActionInvokeMethod(this, "Publish", new object[1] { comment });
		context.AddQuery(query);
	}

	[Remote]
	public void UnPublish(string comment)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && comment != null && comment.Length > 1023)
		{
			throw ClientUtility.CreateArgumentException("comment");
		}
		ClientAction query = new ClientActionInvokeMethod(this, "UnPublish", new object[1] { comment });
		context.AddQuery(query);
	}

	[Remote]
	public void Approve(string comment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Approve", new object[1] { comment });
		context.AddQuery(query);
	}

	[Remote]
	public void Deny(string comment)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Deny", new object[1] { comment });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<int> GetContentVerFromTag(ClientRuntimeContext context, string contentTag)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{df28be1e-74b5-4b21-b73a-2bbac0a23d8a}", "GetContentVerFromTag", new object[1] { contentTag });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public LimitedWebPartManager GetLimitedWebPartManager(PersonalizationScope scope)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<PersonalizationScope, LimitedWebPartManager> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetLimitedWebPartManager", out var value))
		{
			dictionary = (Dictionary<PersonalizationScope, LimitedWebPartManager>)value;
		}
		else
		{
			dictionary = new Dictionary<PersonalizationScope, LimitedWebPartManager>();
			base.ObjectData.MethodReturnObjects["GetLimitedWebPartManager"] = dictionary;
		}
		LimitedWebPartManager value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(scope, out value2))
		{
			return value2;
		}
		value2 = new LimitedWebPartManager(context, new ObjectPathMethod(context, base.Path, "GetLimitedWebPartManager", new object[1] { scope }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[scope] = value2;
		}
		CheckScope(scope);
		return value2;
	}

	[Remote]
	public ClientResult<string> GetPreAuthorizedAccessUrl(int expirationHours)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetPreAuthorizedAccessUrl", new object[1] { expirationHours });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetWOPIFrameUrl(SPWOPIFrameAction action)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetWOPIFrameUrl", new object[1] { action });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	[Remote]
	public void MoveTo(string newUrl, MoveOperations flags)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (newUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("newUrl");
			}
			if (newUrl != null && !Uri.TryCreate(newUrl, UriKind.RelativeOrAbsolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("newUrl");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "MoveTo", new object[2] { newUrl, flags });
		context.AddQuery(query);
	}

	[Remote]
	public void CopyTo(string strNewUrl, bool bOverWrite)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (strNewUrl == null)
			{
				throw ClientUtility.CreateArgumentNullException("strNewUrl");
			}
			if (strNewUrl != null && !Uri.TryCreate(strNewUrl, UriKind.RelativeOrAbsolute, out var _))
			{
				throw ClientUtility.CreateArgumentException("strNewUrl");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "CopyTo", new object[2] { strNewUrl, bOverWrite });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<Stream> OpenBinaryStream()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "OpenBinaryStream", null);
		context.AddQuery(clientAction);
		ClientResult<Stream> clientResult = new ClientResult<Stream>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void SaveBinary(FileSaveBinaryInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && parameters == null)
		{
			throw ClientUtility.CreateArgumentNullException("parameters");
		}
		ClientAction query = new ClientActionInvokeMethod(this, "SaveBinary", new object[1] { parameters });
		context.AddQuery(query);
	}
}
