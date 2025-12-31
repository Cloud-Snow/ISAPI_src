using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of <see cref="T:Microsoft.ProjectServer.Client.Project" /> objects.</summary>
[ScriptType("PS.ProjectCollection", ServerTypeId = "{8d842010-5471-4748-ab8a-ed6df0494f3d}")]
public class ProjectCollection : ClientObjectCollection<PublishedProject>
{
	/// <summary>Creates an instance of the ProjectCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProjectCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the project that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Project.Id" /> value.</summary>
	/// <returns>The project.</returns>
	/// <param name="objectId">The string representation of the project GUID.</param>
	[Remote]
	public PublishedProject GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, PublishedProject> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, PublishedProject>)value;
		}
		else
		{
			dictionary = new Dictionary<string, PublishedProject>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		PublishedProject value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new PublishedProject(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public PublishedProject GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, PublishedProject> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, PublishedProject>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, PublishedProject>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		PublishedProject value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new PublishedProject(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	/// <summary>Adds the project that is specified by the <see cref="T:Microsoft.ProjectServer.Client.ProjectCreationInformation" /> object to the collection.</summary>
	/// <returns>The project.</returns>
	/// <param name="parameters">The properties of the project to create.</param>
	[Remote]
	public PublishedProject Add(ProjectCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		PublishedProject publishedProject = new PublishedProject(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		publishedProject.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(publishedProject.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, publishedProject);
		context.AddQuery(objectIdentityQuery);
		AddChild(publishedProject);
		return publishedProject;
	}

	/// <summary>Removes the specified project from the collection.</summary>
	/// <param name="project">The project to remove.</param>
	[Remote]
	public ClientResult<bool> Remove(PublishedProject project)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { project });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(project);
		return clientResult;
	}

	[Remote]
	public void Validate()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Validate", null);
		context.AddQuery(query);
	}

	/// <summary>Updates the project collection.</summary>
	[Remote]
	public QueueJob Update()
	{
		ClientRuntimeContext context = base.Context;
		return new QueueJob(context, new ObjectPathMethod(context, base.Path, "Update", null));
	}
}
