using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.QueueJob", ServerTypeId = "{0bd5c2ee-0707-4d67-bdcc-12be1d71316a}")]
public class QueueJob : ClientObject
{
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
	public JobState JobState
	{
		get
		{
			CheckUninitializedProperty("JobState");
			return (JobState)base.ObjectData.Properties["JobState"];
		}
	}

	[Remote]
	public QueueMsgType MessageType
	{
		get
		{
			CheckUninitializedProperty("MessageType");
			return (QueueMsgType)base.ObjectData.Properties["MessageType"];
		}
	}

	[Remote]
	public int PercentComplete
	{
		get
		{
			CheckUninitializedProperty("PercentComplete");
			return (int)base.ObjectData.Properties["PercentComplete"];
		}
	}

	[Remote]
	public Project Project
	{
		get
		{
			Project project;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Project", out var value))
			{
				project = (Project)value;
			}
			else
			{
				project = new Project(base.Context, new ObjectPathProperty(base.Context, base.Path, "Project"));
				base.ObjectData.ClientObjectProperties["Project"] = project;
			}
			return project;
		}
	}

	[Remote]
	public User Submitter
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Submitter", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "Submitter"));
				base.ObjectData.ClientObjectProperties["Submitter"] = user;
			}
			return user;
		}
	}

	[Remote]
	public TimeSpan WaitTime
	{
		get
		{
			CheckUninitializedProperty("WaitTime");
			return (TimeSpan)base.ObjectData.Properties["WaitTime"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public QueueJob(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "JobState":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["JobState"] = reader.ReadEnum<JobState>();
			break;
		case "MessageType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MessageType"] = reader.ReadEnum<QueueMsgType>();
			break;
		case "PercentComplete":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PercentComplete"] = reader.ReadInt32();
			break;
		case "Project":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Project", Project, reader);
			Project.FromJson(reader);
			break;
		case "Submitter":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Submitter", Submitter, reader);
			Submitter.FromJson(reader);
			break;
		case "WaitTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WaitTime"] = reader.ReadTimeSpan();
			break;
		}
		return flag;
	}

	[Remote]
	public void Cancel()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Cancel", null);
		context.AddQuery(query);
	}
}
