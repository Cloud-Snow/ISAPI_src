using System.ComponentModel;
using Microsoft.SharePoint.Client.Taxonomy;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.WebNavigationSettings", ServerTypeId = "{00ac02aa-86e2-4d48-aa73-341ed7962374}")]
public sealed class WebNavigationSettings : ClientObject
{
	[Remote]
	public bool AddNewPagesToNavigation
	{
		get
		{
			CheckUninitializedProperty("AddNewPagesToNavigation");
			return (bool)base.ObjectData.Properties["AddNewPagesToNavigation"];
		}
		set
		{
			base.ObjectData.Properties["AddNewPagesToNavigation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AddNewPagesToNavigation", value));
			}
		}
	}

	[Remote]
	public bool CreateFriendlyUrlsForNewPages
	{
		get
		{
			CheckUninitializedProperty("CreateFriendlyUrlsForNewPages");
			return (bool)base.ObjectData.Properties["CreateFriendlyUrlsForNewPages"];
		}
		set
		{
			base.ObjectData.Properties["CreateFriendlyUrlsForNewPages"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CreateFriendlyUrlsForNewPages", value));
			}
		}
	}

	[Remote]
	public StandardNavigationSettings CurrentNavigation
	{
		get
		{
			StandardNavigationSettings standardNavigationSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CurrentNavigation", out var value))
			{
				standardNavigationSettings = (StandardNavigationSettings)value;
			}
			else
			{
				standardNavigationSettings = new StandardNavigationSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "CurrentNavigation"));
				base.ObjectData.ClientObjectProperties["CurrentNavigation"] = standardNavigationSettings;
			}
			return standardNavigationSettings;
		}
	}

	[Remote]
	public StandardNavigationSettings GlobalNavigation
	{
		get
		{
			StandardNavigationSettings standardNavigationSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("GlobalNavigation", out var value))
			{
				standardNavigationSettings = (StandardNavigationSettings)value;
			}
			else
			{
				standardNavigationSettings = new StandardNavigationSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "GlobalNavigation"));
				base.ObjectData.ClientObjectProperties["GlobalNavigation"] = standardNavigationSettings;
			}
			return standardNavigationSettings;
		}
	}

	public WebNavigationSettings(ClientRuntimeContext context, Web web)
		: this(context, new ObjectPathConstructor(context, "{00ac02aa-86e2-4d48-aa73-341ed7962374}", new object[1] { web }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WebNavigationSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AddNewPagesToNavigation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AddNewPagesToNavigation"] = reader.ReadBoolean();
			break;
		case "CreateFriendlyUrlsForNewPages":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CreateFriendlyUrlsForNewPages"] = reader.ReadBoolean();
			break;
		case "CurrentNavigation":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CurrentNavigation", CurrentNavigation, reader);
			CurrentNavigation.FromJson(reader);
			break;
		case "GlobalNavigation":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("GlobalNavigation", GlobalNavigation, reader);
			GlobalNavigation.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public void Update(TaxonomySession taxonomySession)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", new object[1] { taxonomySession });
		context.AddQuery(query);
	}

	[Remote]
	public void ResetToDefaults()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ResetToDefaults", null);
		context.AddQuery(query);
	}
}
