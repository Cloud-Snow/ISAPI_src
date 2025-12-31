using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.InformationPolicy;

[ScriptType("SP.InformationPolicy.ProjectPolicy", ServerTypeId = "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}")]
public class ProjectPolicy : ClientObject
{
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
	}

	[Remote]
	public string EmailBody
	{
		get
		{
			CheckUninitializedProperty("EmailBody");
			return (string)base.ObjectData.Properties["EmailBody"];
		}
		set
		{
			base.ObjectData.Properties["EmailBody"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EmailBody", value));
			}
		}
	}

	[Remote]
	public string EmailBodyWithTeamMailbox
	{
		get
		{
			CheckUninitializedProperty("EmailBodyWithTeamMailbox");
			return (string)base.ObjectData.Properties["EmailBodyWithTeamMailbox"];
		}
		set
		{
			base.ObjectData.Properties["EmailBodyWithTeamMailbox"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EmailBodyWithTeamMailbox", value));
			}
		}
	}

	[Remote]
	public string EmailSubject
	{
		get
		{
			CheckUninitializedProperty("EmailSubject");
			return (string)base.ObjectData.Properties["EmailSubject"];
		}
		set
		{
			base.ObjectData.Properties["EmailSubject"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EmailSubject", value));
			}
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProjectPolicy(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "EmailBody":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EmailBody"] = reader.ReadString();
			break;
		case "EmailBodyWithTeamMailbox":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EmailBodyWithTeamMailbox"] = reader.ReadString();
			break;
		case "EmailSubject":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EmailSubject"] = reader.ReadString();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void SavePolicy()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SavePolicy", null);
		context.AddQuery(query);
	}

	[Remote]
	public static ClientObjectList<ProjectPolicy> GetProjectPolicies(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		return new ClientObjectList<ProjectPolicy>(context, new ObjectPathStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "GetProjectPolicies", new object[1] { web }));
	}

	[Remote]
	public static ProjectPolicy GetCurrentlyAppliedProjectPolicyOnWeb(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		return new ProjectPolicy(context, new ObjectPathStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "GetCurrentlyAppliedProjectPolicyOnWeb", new object[1] { web }));
	}

	[Remote]
	public static void ApplyProjectPolicy(ClientRuntimeContext context, Web web, ProjectPolicy projectPolicy)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient)
		{
			if (web == null)
			{
				throw ClientUtility.CreateArgumentNullException("web");
			}
			if (projectPolicy == null)
			{
				throw ClientUtility.CreateArgumentNullException("projectPolicy");
			}
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "ApplyProjectPolicy", new object[2] { web, projectPolicy });
		context.AddQuery(query);
	}

	[Remote]
	public static void OpenProject(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "OpenProject", new object[1] { web });
		context.AddQuery(query);
	}

	[Remote]
	public static void CloseProject(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "CloseProject", new object[1] { web });
		context.AddQuery(query);
	}

	[Remote]
	public static void PostponeProject(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "PostponeProject", new object[1] { web });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<bool> DoesProjectHavePolicy(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "DoesProjectHavePolicy", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> IsProjectClosed(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "IsProjectClosed", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<DateTime> GetProjectCloseDate(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "GetProjectCloseDate", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<DateTime> clientResult = new ClientResult<DateTime>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<DateTime> GetProjectExpirationDate(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.ValidateOnClient && web == null)
		{
			throw ClientUtility.CreateArgumentNullException("web");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{ec5e0a70-0cc3-408f-a4dc-1bb3495aac75}", "GetProjectExpirationDate", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<DateTime> clientResult = new ClientResult<DateTime>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
