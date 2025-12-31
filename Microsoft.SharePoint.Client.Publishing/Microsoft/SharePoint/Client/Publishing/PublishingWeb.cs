using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.PublishingWeb", ServerTypeId = "{55927360-235b-4ace-9dcf-c574d6e517ea}")]
public sealed class PublishingWeb : ClientObject
{
	[Remote]
	public Web Web
	{
		get
		{
			Web web;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Web", out var value))
			{
				web = (Web)value;
			}
			else
			{
				web = new Web(base.Context, new ObjectPathProperty(base.Context, base.Path, "Web"));
				base.ObjectData.ClientObjectProperties["Web"] = web;
			}
			return web;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishingWeb(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "Web")
		{
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Web", Web, reader);
			Web.FromJson(reader);
		}
		return flag;
	}

	[Remote]
	public PublishingPage AddPublishingPage(PublishingPageInformation pageInformation)
	{
		ClientRuntimeContext context = base.Context;
		PublishingPage publishingPage = new PublishingPage(context, new ObjectPathMethod(context, base.Path, "AddPublishingPage", new object[1] { pageInformation }));
		publishingPage.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(publishingPage.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, publishingPage);
		context.AddQuery(objectIdentityQuery);
		return publishingPage;
	}

	[Remote]
	public static PublishingWeb GetPublishingWeb(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new PublishingWeb(context, new ObjectPathStaticMethod(context, "{55927360-235b-4ace-9dcf-c574d6e517ea}", "GetPublishingWeb", new object[1] { web }));
	}
}
