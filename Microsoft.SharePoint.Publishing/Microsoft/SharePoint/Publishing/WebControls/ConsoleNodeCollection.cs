using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Derives from the abstract class <see cref="T: System.Collections.CollectionBase" /> to provide a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object collection class.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ConsoleNodeCollection : System.Collections.CollectionBase, ICollection<ConsoleNode>, IEnumerable<ConsoleNode>, IEnumerable
{
	internal const string ConfigMenuKey = "ConfigMenu";

	private Hashtable nodeHash;

	private ConsoleNode myParent;

	/// <summary>Sets whether the collection is synchronized.</summary>
	/// <returns>true if the collection is synchronized (thread safe); otherwise, false.</returns>
	public static bool IsSynchronized => false;

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object at the location specified by the <paramref name="index" /> parameter.</summary>
	/// <returns>The ConsoleNode item at the specified index.</returns>
	/// <param name="index">The index into the collection at which to get or set a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</param>
	public ConsoleNode this[int index]
	{
		get
		{
			return (ConsoleNode)((IList)this)[index];
		}
		set
		{
			((IList)this)[index] = value;
		}
	}

	/// <summary>Gets an object that can be used to synchronize access to the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNodeCollection" />.</summary>
	public static object SyncRoot => null;

	/// <summary>Sets whether the collection is read-only.</summary>
	/// <returns>true if the collection is read-only; otherwise false.</returns>
	public bool IsReadOnly
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return false;
		}
	}

	private ConsoleNodeCollection()
	{
	}

	internal ConsoleNodeCollection(ConsoleNode parentNode)
	{
		nodeHash = new Hashtable();
		myParent = parentNode;
	}

	private static bool ShouldAddNode(ConsoleNode node)
	{
		if (node.UIVersion == 0)
		{
			return true;
		}
		return node.UIVersion == SPContext.Current.Web.UIVersion;
	}

	/// <summary>Appends <paramref name="node" /> to the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNodeCollection" /> object.</summary>
	/// <param name="node">The <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object to append to the collection.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Add(ConsoleNode node)
	{
		if (!ShouldAddNode(node))
		{
			return;
		}
		if (node != null && !string.IsNullOrEmpty(node.ChangedNodeId) && nodeHash.ContainsKey(node.ChangedNodeId))
		{
			if (node.ConfigMenu == ConfigMenuOptions.Modify)
			{
				if (nodeHash[node.ChangedNodeId] is ConsoleNode consoleNode)
				{
					if (!string.IsNullOrEmpty(node.Text))
					{
						consoleNode.Text = node.Text;
					}
					if (!string.IsNullOrEmpty(node.ImageUrl))
					{
						consoleNode.ImageUrl = node.ImageUrl;
						consoleNode.UseActionImageUrl = false;
					}
					if (!string.IsNullOrEmpty(node.Description))
					{
						consoleNode.Description = node.Description;
					}
					if (!string.IsNullOrEmpty(node.Id))
					{
						consoleNode.Id = node.Id;
					}
					if (node.Sequence != 0)
					{
						consoleNode.Sequence = node.Sequence;
					}
					if (node.MenuGroupId != 0)
					{
						consoleNode.MenuGroupId = node.MenuGroupId;
					}
				}
			}
			else if (node.ConfigMenu == ConfigMenuOptions.Replace)
			{
				if (nodeHash[node.ChangedNodeId] is ConsoleNode consoleNode2)
				{
					if (consoleNode2.ConfigMenu == ConfigMenuOptions.Add)
					{
						node.ConfigMenu = ConfigMenuOptions.Add;
						if (node.Attributes != null)
						{
							node.Attributes.Remove("ConfigMenu");
							node.Attributes.Add("ConfigMenu", ConfigMenuOptions.Add.ToString());
						}
					}
					Remove(consoleNode2);
				}
				nodeHash.Remove(node.ChangedNodeId);
				addNodeToCollection(node);
			}
			else if (node.ConfigMenu == ConfigMenuOptions.Delete && nodeHash[node.ChangedNodeId] is ConsoleNode consoleNode3)
			{
				if (consoleNode3.ConfigMenu != ConfigMenuOptions.Add)
				{
					consoleNode3.ConfigMenu = ConfigMenuOptions.Delete;
				}
				else
				{
					Remove(consoleNode3);
				}
			}
		}
		else
		{
			addNodeToCollection(node);
		}
	}

	private void addNodeToCollection(ConsoleNode node)
	{
		base.List.Add(node);
		node.ParentNode = myParent;
		if (!string.IsNullOrEmpty(node.OriginalId))
		{
			nodeHash.Add(node.OriginalId, node);
		}
	}

	/// <summary>Removes a node from the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNodeCollection" /> at the specified <paramref name="index" />.</summary>
	/// <param name="index">The index of the node to remove from the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNodeCollection" />. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Remove(int index)
	{
		if (index > checked(base.Count - 1) || index < 0)
		{
			ULS.SendTraceTag(913274486u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Attempted to access a ConsoleNode out of range in the ConsoleNodeCollection.");
			throw new ArgumentOutOfRangeException("index");
		}
		base.List.RemoveAt(index);
	}

	/// <summary>Returns an enumerator object to traverse the collection.</summary>
	/// <returns>An IEnumerator object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public new IEnumerator GetEnumerator()
	{
		return base.GetEnumerator();
	}

	/// <summary>Determines if the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object is contained in the collection.</summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object specified by the <paramref name="value" /> parameter is contained in the collection.</returns>
	/// <param name="value">The <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object to search for in the collection.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool Contains(ConsoleNode value)
	{
		return ((IList)this).Contains((object)value);
	}

	/// <summary>Inserts the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object specified by the <paramref name="value" /> parameter into the collection after the index specified by the <paramref name="index" /> parameter.</summary>
	/// <param name="index">The index into the collection after which the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object is to be inserted.</param>
	/// <param name="value">The <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object to insert into the collection.</param>
	public void Insert(int index, ConsoleNode value)
	{
		((IList)this).Insert(index, (object)value);
	}

	/// <summary>Returns the index of the given <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object specified by the <paramref name="value" /> parameter.</summary>
	/// <param name="value">The <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object whose index in the collection is to be returned.</param>
	public int IndexOf(ConsoleNode value)
	{
		return ((IList)this).IndexOf((object)value);
	}

	/// <summary>Copies items in the collection, starting from the value specified by the index parameter into the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> array specified by the <paramref name="array" /> parameter.</summary>
	/// <param name="array">The <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> array into which to copy items from the collection.</param>
	/// <param name="index">The starting index from which to start copying items in the collection.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void CopyTo(ConsoleNode[] array, int index)
	{
		((ICollection)this).CopyTo((Array)array, index);
	}

	/// <summary>Removes the first occurrence of a specific node from the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNodeCollection" /> object.</summary>
	/// <param name="node">The node to remove from the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNodeCollection" />. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool Remove(ConsoleNode node)
	{
		for (int i = 0; i < base.Count; i = checked(i + 1))
		{
			if (this[i] == node)
			{
				Remove(i);
				return true;
			}
		}
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator<ConsoleNode> IEnumerable<ConsoleNode>.GetEnumerator()
	{
		return GetEnumerator() as IEnumerator<ConsoleNode>;
	}
}
