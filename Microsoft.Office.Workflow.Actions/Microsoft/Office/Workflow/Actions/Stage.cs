using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Xml;
using Microsoft.Office.Workflow.Utility;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow.Actions;

[Serializable]
internal class Stage : IStage, ICloneable
{
	private SPItemKey _itemId;

	private List<Contact> _contacts;

	private AssignmentOrderType _assignmentType;

	private int _stageNumber;

	private Hashtable _additionalProperties;

	internal static readonly string[] AllowedNamespaces = new string[2] { "http://schemas.microsoft.com/office/infopath/2003/myXSD", "http://schemas.microsoft.com/office/infopath/2009/WSSList/dataFields" };

	public SPItemKey ItemId
	{
		get
		{
			return _itemId;
		}
		set
		{
			_itemId = value;
		}
	}

	public List<Contact> Contacts
	{
		get
		{
			if (_contacts == null)
			{
				_contacts = new List<Contact>();
			}
			return _contacts;
		}
	}

	public AssignmentOrderType AssignmentType
	{
		get
		{
			return _assignmentType;
		}
		set
		{
			_assignmentType = value;
		}
	}

	public int StageNumber
	{
		get
		{
			return _stageNumber;
		}
		set
		{
			_stageNumber = value;
		}
	}

	public Hashtable AdditionalProperties
	{
		get
		{
			if (_additionalProperties == null)
			{
				_additionalProperties = new Hashtable();
			}
			return _additionalProperties;
		}
		set
		{
			_additionalProperties = value;
		}
	}

	public bool IsStageDone => Contacts.Count == 0;

	public bool ExistMoreTasksToAssign
	{
		get
		{
			if (AssignmentType == AssignmentOrderType.Parallel)
			{
				return Contacts.Count > 0;
			}
			return false;
		}
	}

	public void ActivateStage(bool expandGroups, SPWeb currentWeb, CultureInfo currentUICulture, int curAssignedTaskCount)
	{
		Contact[] array = Contacts.ToArray();
		if (expandGroups)
		{
			bool reachedMaxCount = false;
			array = Contact.ExpandGroups(currentWeb, array, 2000 - curAssignedTaskCount, out reachedMaxCount);
			if (reachedMaxCount)
			{
				throw new ArgumentException(SR.GetString(SR.Ids.TooManyRecipientsError, currentUICulture));
			}
		}
		Contacts.Clear();
		Contacts.AddRange(array);
	}

	public OneTaskProperties GetNextTaskProperties()
	{
		OneTaskProperties oneTaskProperties = new OneTaskProperties();
		oneTaskProperties.AssignedToContact = Contacts[0];
		foreach (DictionaryEntry additionalProperty in AdditionalProperties)
		{
			if (additionalProperty.Value != null)
			{
				oneTaskProperties._creationProperties.ExtendedProperties[additionalProperty.Key] = additionalProperty.Value;
			}
		}
		oneTaskProperties.StageNum = StageNumber;
		Contacts.RemoveAt(0);
		return oneTaskProperties;
	}

	public object Clone()
	{
		Stage stage = new Stage();
		stage.Contacts.AddRange(Contacts);
		stage.AssignmentType = AssignmentType;
		stage.StageNumber = StageNumber;
		stage.AdditionalProperties = (Hashtable)AdditionalProperties.Clone();
		stage.ItemId = ItemId;
		return stage;
	}

	public void Update(IStage stage)
	{
		Contacts.Clear();
		Contacts.AddRange(stage.Contacts);
		AssignmentType = stage.AssignmentType;
		StageNumber = stage.StageNumber;
		if (stage.AdditionalProperties.Count > 0)
		{
			AdditionalProperties = (Hashtable)stage.AdditionalProperties.Clone();
		}
		ItemId = stage.ItemId;
	}

	internal static Stage StageFromXml(XmlElement assignmentNode, XmlNamespaceManager xns, SPItemKey itemId, SPWeb web)
	{
		if (assignmentNode == null || xns == null || assignmentNode.LocalName != "Assignment")
		{
			throw new ArgumentException();
		}
		Stage stage = new Stage();
		XmlNodeList childNodes = assignmentNode.ChildNodes;
		foreach (XmlNode item in childNodes)
		{
			if (!IsAllowedNamespace(item.NamespaceURI))
			{
				throw new InvalidOperationException();
			}
			if (item.LocalName == "Assignee")
			{
				stage.Contacts.AddRange(Contact.ToContacts(item.InnerXml, web));
			}
			else if (item.LocalName == "AssignmentType")
			{
				try
				{
					stage.AssignmentType = (AssignmentOrderType)Enum.Parse(typeof(AssignmentOrderType), item.InnerText);
				}
				catch (ArgumentException)
				{
					stage.AssignmentType = AssignmentOrderType.Serial;
				}
			}
			else if (item.LocalName == "Stage")
			{
				stage.StageNumber = int.Parse(item.InnerText, CultureInfo.InvariantCulture);
			}
			else
			{
				stage.AdditionalProperties.Add(item.LocalName, item.InnerText);
			}
		}
		stage.ItemId = itemId;
		return stage;
	}

	internal static Stage StageFromStrUser(string strUser, int itemId, SPWeb web)
	{
		if (itemId <= 0)
		{
			throw new ArgumentException();
		}
		Stage stage = new Stage();
		stage.ItemId = new SPItemKey(itemId);
		stage.AssignmentType = AssignmentOrderType.Parallel;
		if (!string.IsNullOrEmpty(strUser))
		{
			stage.Contacts.Add(Contact.FromSharePointUserString(strUser, web));
		}
		return stage;
	}

	internal static Stage StageFromSPFieldUserValueCollection(SPFieldUserValueCollection fuvc, int itemId, SPWeb web)
	{
		if (itemId <= 0)
		{
			throw new ArgumentException();
		}
		Stage stage = new Stage();
		stage.ItemId = new SPItemKey(itemId);
		stage.AssignmentType = AssignmentOrderType.Parallel;
		if (fuvc == null)
		{
			return stage;
		}
		foreach (SPFieldUserValue item in fuvc)
		{
			stage.Contacts.Add(Contact.FromPrincipalID(item.LookupId, web));
		}
		return stage;
	}

	internal static bool IsAllowedNamespace(string ns)
	{
		string[] allowedNamespaces = AllowedNamespaces;
		foreach (string strA in allowedNamespaces)
		{
			if (string.Compare(strA, ns, StringComparison.Ordinal) == 0)
			{
				return true;
			}
		}
		return false;
	}
}
