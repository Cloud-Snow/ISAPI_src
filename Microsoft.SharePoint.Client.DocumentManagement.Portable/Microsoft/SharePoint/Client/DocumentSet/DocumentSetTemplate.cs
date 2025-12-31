using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DocumentSet;

[ScriptType("SP.DocumentSet.DocumentSetTemplate", ServerTypeId = "{1554af8c-7213-418c-a4a8-b06e7603c68a}")]
public class DocumentSetTemplate : ClientObject
{
	[Remote]
	public AllowedContentTypeCollection AllowedContentTypes
	{
		get
		{
			AllowedContentTypeCollection allowedContentTypeCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AllowedContentTypes", out var value))
			{
				allowedContentTypeCollection = (AllowedContentTypeCollection)value;
			}
			else
			{
				allowedContentTypeCollection = new AllowedContentTypeCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "AllowedContentTypes"));
				base.ObjectData.ClientObjectProperties["AllowedContentTypes"] = allowedContentTypeCollection;
			}
			return allowedContentTypeCollection;
		}
	}

	[Remote]
	public DefaultDocumentCollection DefaultDocuments
	{
		get
		{
			DefaultDocumentCollection defaultDocumentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("DefaultDocuments", out var value))
			{
				defaultDocumentCollection = (DefaultDocumentCollection)value;
			}
			else
			{
				defaultDocumentCollection = new DefaultDocumentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "DefaultDocuments"));
				base.ObjectData.ClientObjectProperties["DefaultDocuments"] = defaultDocumentCollection;
			}
			return defaultDocumentCollection;
		}
	}

	[Remote]
	public SharedFieldCollection SharedFields
	{
		get
		{
			SharedFieldCollection sharedFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SharedFields", out var value))
			{
				sharedFieldCollection = (SharedFieldCollection)value;
			}
			else
			{
				sharedFieldCollection = new SharedFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "SharedFields"));
				base.ObjectData.ClientObjectProperties["SharedFields"] = sharedFieldCollection;
			}
			return sharedFieldCollection;
		}
	}

	[Remote]
	public WelcomePageFieldCollection WelcomePageFields
	{
		get
		{
			WelcomePageFieldCollection welcomePageFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WelcomePageFields", out var value))
			{
				welcomePageFieldCollection = (WelcomePageFieldCollection)value;
			}
			else
			{
				welcomePageFieldCollection = new WelcomePageFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "WelcomePageFields"));
				base.ObjectData.ClientObjectProperties["WelcomePageFields"] = welcomePageFieldCollection;
			}
			return welcomePageFieldCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DocumentSetTemplate(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllowedContentTypes":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AllowedContentTypes", AllowedContentTypes, reader);
			AllowedContentTypes.FromJson(reader);
			break;
		case "DefaultDocuments":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("DefaultDocuments", DefaultDocuments, reader);
			DefaultDocuments.FromJson(reader);
			break;
		case "SharedFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SharedFields", SharedFields, reader);
			SharedFields.FromJson(reader);
			break;
		case "WelcomePageFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WelcomePageFields", WelcomePageFields, reader);
			WelcomePageFields.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public static ClientResult<ContentTypeId> GetContentTypeId(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1554af8c-7213-418c-a4a8-b06e7603c68a}", "GetContentTypeId", null);
		context.AddQuery(clientAction);
		ClientResult<ContentTypeId> clientResult = new ClientResult<ContentTypeId>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static DocumentSetTemplate GetDocumentSetTemplate(ClientRuntimeContext context, ContentType ct)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new DocumentSetTemplate(context, new ObjectPathStaticMethod(context, "{1554af8c-7213-418c-a4a8-b06e7603c68a}", "GetDocumentSetTemplate", new object[1] { ct }));
	}

	[Remote]
	public static ClientResult<bool> IsChildOfDocumentSetContentType(ClientRuntimeContext context, ContentType ct)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1554af8c-7213-418c-a4a8-b06e7603c68a}", "IsChildOfDocumentSetContentType", new object[1] { ct });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void Update(bool bPushDown)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", new object[1] { bPushDown });
		context.AddQuery(query);
	}
}
