using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Navigation;

/// <summary>A collection of <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> objects. This class inherits from <see cref="T:Microsoft.SharePoint.SPBaseCollection" />.</summary>
[ClientCallableType(Name = "NavigationNodeCollection", ServerTypeId = "{2d818ed7-8fef-4a1c-bceb-a9404dfa482f}", CollectionChildItemType = typeof(SPNavigationNode), CollectionIndexerMethodClientName = "GetById", CollectionCreateEntityMethodClientName = "Create", SampleUrl = "{apiroot}/web/navigation/quicklaunch")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPNavigationNodeCollection : SPBaseCollection
{
	private SPNavigation m_Navigation;

	private int m_iCount;

	private int m_iParentId;

	internal override bool IsDirty => false;

	/// <summary>Gets a navigation object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigation" />) for the collection.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Navigation.SPNavigation" /> object.</returns>
	public SPNavigation Navigation => m_Navigation;

	/// <summary>Gets the parent node (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) of the node collection.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object representing the parent node of the node collection.</returns>
	public SPNavigationNode Parent => Navigation.GetNodeById(m_iParentId);

	internal int ParentId => m_iParentId;

	/// <summary>Gets the number of <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> objects in the collection.</summary>
	/// <returns>Returns an integer specifying the number of node objects (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />).</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_iCount;
		}
	}

	/// <summary>Identifies a specific node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) by using an integer that specifies its index in the collection.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object.</returns>
	/// <param name="index">Integer specifying the node object index position in the collection.</param>
	public SPNavigationNode this[[ClientCallableParameter] int index]
	{
		[ClientCallableMethod(CacheReturnValue = true, Name = "GetByIndex", ClientLibraryTargets = ClientLibraryTargets.RESTful, OperationType = OperationType.Read)]
		get
		{
			if (index < 0 || index >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return new SPNavigationNode(m_iParentId, index, Navigation);
		}
	}

	internal SPNavigationNodeCollection(int parentId, int count, SPNavigation navigation)
	{
		m_iParentId = parentId;
		m_iCount = count;
		m_Navigation = navigation;
	}

	internal override object ItemAtIndex(int index)
	{
		return this[index];
	}

	internal override void Undirty()
	{
	}

	[ClientCallableMethod(CacheReturnValue = true, ClientLibraryTargets = ClientLibraryTargets.RESTful, OperationType = OperationType.Read)]
	internal SPNavigationNode GetById(int id)
	{
		if (Navigation == null)
		{
			return null;
		}
		return Navigation.GetNodeById(id);
	}

	/// <summary>Adds a node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) as the first node in the collection.</summary>
	/// <returns>Returns a navigation node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />).</returns>
	/// <param name="node">Specifies the node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) to add to the collection.</param>
	public SPNavigationNode AddAsFirst(SPNavigationNode node)
	{
		return AddInternal(node, -1);
	}

	/// <summary>Adds a node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) as the last node in the collection.</summary>
	/// <returns>Returns a navigation node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />).</returns>
	/// <param name="node">Specifies the node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) to add to the collection.</param>
	public SPNavigationNode AddAsLast(SPNavigationNode node)
	{
		return AddInternal(node, -2);
	}

	/// <summary>Adds a node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) to the collection.</summary>
	/// <returns>Returns a navigation node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />).</returns>
	/// <param name="node">Specifies the node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) to add to the collection.</param>
	/// <param name="previousNode">Specifies the position in the node collection at which to add the new node object, by identifying the node previous to the position where the new node is inserted.</param>
	public SPNavigationNode Add(SPNavigationNode node, SPNavigationNode previousNode)
	{
		return AddInternal(node, previousNode.Id);
	}

	[ClientCallableMethod(ReturnObjectIdentity = true, AddReturnValueToCollection = true, ClientLibraryTargets = ClientLibraryTargets.NonRESTful, ClientMethodEndCodeSnippet = "ret.InitFromCreationInformation({0});")]
	internal SPNavigationNode Add([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPNavigationNodeCreationInformation parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		SPNavigationNode node = new SPNavigationNode(parameters.Title, parameters.Url, parameters.IsExternal);
		int iPreviousNodeId = -1;
		if (parameters.PreviousNode != null)
		{
			iPreviousNodeId = parameters.PreviousNode.Id;
		}
		else if (parameters.AsLastNode)
		{
			iPreviousNodeId = -2;
		}
		return AddInternal(node, iPreviousNodeId);
	}

	[ClientCallableMethod(Name = "Create", ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal SPNavigationNode Create_Client(SPNavigationNodeEntityData parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		SPNavigationNode node = new SPNavigationNode(parameters.Title, parameters.Url);
		node = AddAsLast(node);
		if (node != null && RESTfulCreateOperationContext.Current != null)
		{
			RESTfulCreateOperationContext.Current.Update(node);
			node.Update();
		}
		return node;
	}

	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	internal void MoveAfter(int nodeId, int previousNodeId)
	{
		SPNavigationNode byId = GetById(nodeId);
		SPNavigationNode byId2 = GetById(previousNodeId);
		byId.Move(this, byId2);
	}

	private SPNavigationNode AddInternal(SPNavigationNode node, int iPreviousNodeId)
	{
		if (Navigation.UseShared && ParentId == 1002)
		{
			throw new SPException(SPResource.GetString("CannotUpdateTopNav"));
		}
		node.Navigation = Navigation;
		node.AddInternal(iPreviousNodeId, m_iParentId, bAddToQuickLaunch: false, bAddToSearchNav: false);
		m_iCount++;
		return node;
	}

	/// <summary>Deletes the specified <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object from the collection.</summary>
	/// <param name="node">Specifies the node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) to delete from the collection.</param>
	public void Delete(SPNavigationNode node)
	{
		if (node.Parent.Id == m_iParentId)
		{
			node.Delete();
			m_iCount--;
			return;
		}
		throw new ArgumentException();
	}

	/// <summary>Copies all members of the <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> collection to the specified array, starting at the specified destination array index.</summary>
	/// <param name="array">The <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> collection array.</param>
	/// <param name="index">Location in the destination array to which the collection is copied.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ArrayOfSPTypesParameter)]
	public void CopyTo(SPNavigationNode[] array, int index)
	{
		if (array == null)
		{
			throw new ArgumentNullException();
		}
		if (index < 0)
		{
			throw new ArgumentOutOfRangeException();
		}
		if (array.Rank != 1 || index >= array.Length || Count + index > array.Length)
		{
			throw new ArgumentException();
		}
		for (int i = 0; i < Count; i++)
		{
			array[index + i] = this[i];
		}
	}

	internal int GetNodeIndex(SPNavigationNode node)
	{
		if (node == null)
		{
			return -1;
		}
		for (int i = 0; i < Count; i++)
		{
			if (this[i].Id == node.Id)
			{
				return i;
			}
		}
		return -1;
	}
}
