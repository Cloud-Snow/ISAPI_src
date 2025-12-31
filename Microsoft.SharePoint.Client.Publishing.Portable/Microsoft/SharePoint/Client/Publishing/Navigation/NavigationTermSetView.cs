using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.NavigationTermSetView", ServerTypeId = "{097234e9-47da-431f-bd12-173c296b187b}")]
public sealed class NavigationTermSetView : ClientObject
{
	[Remote]
	public bool ExcludeDeprecatedTerms
	{
		get
		{
			CheckUninitializedProperty("ExcludeDeprecatedTerms");
			return (bool)base.ObjectData.Properties["ExcludeDeprecatedTerms"];
		}
		set
		{
			base.ObjectData.Properties["ExcludeDeprecatedTerms"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ExcludeDeprecatedTerms", value));
			}
			if (base.Context == null)
			{
				ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(base.Path);
				base.Context.AddQueryIdAndResultObject(objectIdentityQuery.Id, this);
				base.Context.AddQuery(objectIdentityQuery);
			}
		}
	}

	[Remote]
	public bool ExcludeTermsByPermissions
	{
		get
		{
			CheckUninitializedProperty("ExcludeTermsByPermissions");
			return (bool)base.ObjectData.Properties["ExcludeTermsByPermissions"];
		}
		set
		{
			base.ObjectData.Properties["ExcludeTermsByPermissions"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ExcludeTermsByPermissions", value));
			}
			if (base.Context == null)
			{
				ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(base.Path);
				base.Context.AddQueryIdAndResultObject(objectIdentityQuery.Id, this);
				base.Context.AddQuery(objectIdentityQuery);
			}
		}
	}

	[Remote]
	public bool ExcludeTermsByProvider
	{
		get
		{
			CheckUninitializedProperty("ExcludeTermsByProvider");
			return (bool)base.ObjectData.Properties["ExcludeTermsByProvider"];
		}
		set
		{
			base.ObjectData.Properties["ExcludeTermsByProvider"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ExcludeTermsByProvider", value));
			}
			if (base.Context == null)
			{
				ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(base.Path);
				base.Context.AddQueryIdAndResultObject(objectIdentityQuery.Id, this);
				base.Context.AddQuery(objectIdentityQuery);
			}
		}
	}

	[Remote]
	public string ServerRelativeSiteUrl
	{
		get
		{
			CheckUninitializedProperty("ServerRelativeSiteUrl");
			return (string)base.ObjectData.Properties["ServerRelativeSiteUrl"];
		}
	}

	[Remote]
	public string ServerRelativeWebUrl
	{
		get
		{
			CheckUninitializedProperty("ServerRelativeWebUrl");
			return (string)base.ObjectData.Properties["ServerRelativeWebUrl"];
		}
	}

	[Remote]
	public string SiteMapProviderName
	{
		get
		{
			CheckUninitializedProperty("SiteMapProviderName");
			return (string)base.ObjectData.Properties["SiteMapProviderName"];
		}
		set
		{
			base.ObjectData.Properties["SiteMapProviderName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SiteMapProviderName", value));
			}
			if (base.Context == null)
			{
				ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(base.Path);
				base.Context.AddQueryIdAndResultObject(objectIdentityQuery.Id, this);
				base.Context.AddQuery(objectIdentityQuery);
			}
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

	[Remote]
	public string WebTitle
	{
		get
		{
			CheckUninitializedProperty("WebTitle");
			return (string)base.ObjectData.Properties["WebTitle"];
		}
	}

	public NavigationTermSetView(ClientRuntimeContext context, Web web, string siteMapProviderName)
		: this(context, new ObjectPathConstructor(context, "{097234e9-47da-431f-bd12-173c296b187b}", new object[2] { web, siteMapProviderName }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationTermSetView(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ExcludeDeprecatedTerms":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExcludeDeprecatedTerms"] = reader.ReadBoolean();
			break;
		case "ExcludeTermsByPermissions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExcludeTermsByPermissions"] = reader.ReadBoolean();
			break;
		case "ExcludeTermsByProvider":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExcludeTermsByProvider"] = reader.ReadBoolean();
			break;
		case "ServerRelativeSiteUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeSiteUrl"] = reader.ReadString();
			break;
		case "ServerRelativeWebUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeWebUrl"] = reader.ReadString();
			break;
		case "SiteMapProviderName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SiteMapProviderName"] = reader.ReadString();
			break;
		case "WebId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebId"] = reader.ReadGuid();
			break;
		case "WebTitle":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WebTitle"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public static NavigationTermSetView CreateEmptyInstance(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		NavigationTermSetView navigationTermSetView = new NavigationTermSetView(context, new ObjectPathStaticMethod(context, "{097234e9-47da-431f-bd12-173c296b187b}", "CreateEmptyInstance", null));
		navigationTermSetView.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTermSetView.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTermSetView);
		context.AddQuery(objectIdentityQuery);
		return navigationTermSetView;
	}

	[Remote]
	public NavigationTermSetView GetCopy()
	{
		ClientRuntimeContext context = base.Context;
		return new NavigationTermSetView(context, new ObjectPathMethod(context, base.Path, "GetCopy", null));
	}
}
