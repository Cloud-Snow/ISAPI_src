using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml;
using Microsoft.Office.Workflow.Utility;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow.Actions;

[Serializable]
public class StageContainer
{
	internal class AssignmentSortByStageComparer : IComparer<XmlElement>
	{
		int IComparer<XmlElement>.Compare(XmlElement a, XmlElement b)
		{
			int stageNum = 0;
			int stageNum2 = 0;
			if (StageNumFromAssignmentNode(a, out stageNum) && StageNumFromAssignmentNode(b, out stageNum2))
			{
				return stageNum.CompareTo(stageNum2);
			}
			throw new InvalidOperationException();
		}
	}

	private List<IStage> _stages;

	private int _serialSetNumber;

	internal List<IStage> Stages
	{
		get
		{
			if (_stages == null)
			{
				_stages = new List<IStage>();
			}
			return _stages;
		}
	}

	internal IStage CurrentStage
	{
		get
		{
			if (_serialSetNumber < 0 || _serialSetNumber >= Stages.Count)
			{
				return null;
			}
			return Stages[_serialSetNumber];
		}
	}

	internal IStage NextStage
	{
		get
		{
			if (_serialSetNumber < 0 || _serialSetNumber + 1 >= Stages.Count)
			{
				return null;
			}
			return Stages[_serialSetNumber + 1];
		}
	}

	internal List<IStage> FutureStages
	{
		get
		{
			if (Stages.Count == 0)
			{
				return new List<IStage>();
			}
			if (_serialSetNumber < 0)
			{
				return Stages;
			}
			if (_serialSetNumber < Stages.Count)
			{
				return Stages.GetRange(_serialSetNumber, Stages.Count - _serialSetNumber);
			}
			return new List<IStage>();
		}
	}

	internal List<Contact> FutureAssignees
	{
		get
		{
			List<Contact> list = new List<Contact>();
			int num = _serialSetNumber;
			if (num < 0)
			{
				num = 0;
			}
			for (int i = num; i < Stages.Count; i++)
			{
				list.AddRange(Stages[i].Contacts);
			}
			return list;
		}
	}

	internal void AddStage(Stage stage)
	{
		Stages.Add(stage);
	}

	internal bool MoveToNextStage(bool expandGroups, SPWeb web, CultureInfo currentUICulture, int assignedCount)
	{
		while (_serialSetNumber + 1 < Stages.Count)
		{
			_serialSetNumber++;
			CurrentStage.ActivateStage(expandGroups, web, currentUICulture, assignedCount);
			if (!CurrentStage.IsStageDone)
			{
				return true;
			}
		}
		return false;
	}

	internal void ResetToStageZero()
	{
		_serialSetNumber = -1;
	}

	internal void AppendOneUserAsSerial(Contact newUser)
	{
		IStage stage = null;
		stage = ((Stages.Count <= 0) ? new Stage() : (Stages[Stages.Count - 1].Clone() as IStage));
		stage.Contacts.Clear();
		stage.Contacts.Add(newUser);
		Stages.Add(stage);
	}

	internal static StageContainer CreateSimple()
	{
		StageContainer stageContainer = new StageContainer();
		stageContainer._serialSetNumber = -1;
		return stageContainer;
	}

	internal static StageContainer CreateFromString(SPWeb web, SPItemKey itemId, string assignmentString)
	{
		StageContainer stageContainer = new StageContainer();
		stageContainer._serialSetNumber = -1;
		stageContainer.UpdateFromString(web, itemId, assignmentString);
		return stageContainer;
	}

	internal void UpdateFromString(SPWeb web, SPItemKey itemId, string assignmentString)
	{
		if (string.IsNullOrEmpty(assignmentString))
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		StringReader stringReader = null;
		try
		{
			stringReader = new StringReader(assignmentString);
			using XmlTextReader xmlTextReader = new XmlTextReader(stringReader);
			stringReader = null;
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		finally
		{
			if (stringReader != null)
			{
				stringReader.Close();
				stringReader = null;
			}
		}
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument.NameTable);
		xmlNamespaceManager.AddNamespace("my", "http://schemas.microsoft.com/office/infopath/2003/myXSD");
		xmlNamespaceManager.AddNamespace("pc", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
		XmlNode xmlNode = xmlDocument.SelectSingleNode("/*[local-name()='Assignments']", xmlNamespaceManager);
		if (!Stage.IsAllowedNamespace(xmlNode.NamespaceURI))
		{
			throw new InvalidOperationException();
		}
		XmlNodeList xmlNodeList = xmlNode.SelectNodes("*[local-name()='Assignment']", xmlNamespaceManager);
		int num = 0;
		List<XmlElement> list = new List<XmlElement>();
		List<XmlElement> list2 = new List<XmlElement>();
		foreach (XmlNode item in xmlNodeList)
		{
			if (!Stage.IsAllowedNamespace(item.NamespaceURI))
			{
				throw new InvalidOperationException();
			}
			if (!(item is XmlElement xmlElement))
			{
				continue;
			}
			list2.Add(xmlElement);
			int stageNum = 0;
			if (StageNumFromAssignmentNode(xmlElement, out stageNum))
			{
				if (stageNum >= num)
				{
					num = stageNum + 1;
				}
			}
			else
			{
				list.Add(xmlElement);
			}
		}
		if (_serialSetNumber == -1)
		{
			foreach (XmlElement item2 in list)
			{
				if (item2.SelectSingleNode("*[local-name()='Stage']") is XmlElement xmlElement2)
				{
					xmlElement2.InnerText = num.ToString(CultureInfo.InvariantCulture);
					num++;
				}
			}
			AssignmentSortByStageComparer comparer = new AssignmentSortByStageComparer();
			Sorts.MergeSort(list2, comparer);
			{
				foreach (XmlElement item3 in list2)
				{
					AddStage(Stage.StageFromXml(item3, xmlNamespaceManager, itemId, web));
				}
				return;
			}
		}
		foreach (XmlElement item4 in list2)
		{
			Stage stage = Stage.StageFromXml(item4, xmlNamespaceManager, itemId, web);
			Stages[stage.StageNumber].Update(stage);
		}
	}

	internal void UpdateFromContacts(Contact[] contacts)
	{
		if (_serialSetNumber + 1 != Stages.Count)
		{
			Stages.RemoveRange(_serialSetNumber + 1, Stages.Count - _serialSetNumber - 1);
		}
		CurrentStage.Contacts.Clear();
		if (contacts != null)
		{
			IStage stage = CurrentStage.Clone() as IStage;
			stage.Contacts.Clear();
			stage.Contacts.AddRange(contacts);
			stage.AssignmentType = AssignmentOrderType.Parallel;
			Stages.Add(stage);
		}
	}

	internal static bool StageNumFromAssignmentNode(XmlElement node, out int stageNum)
	{
		if (node == null)
		{
			throw new InvalidOperationException();
		}
		XmlNode xmlNode = node.SelectSingleNode("*[local-name()='Stage']");
		if (xmlNode == null)
		{
			xmlNode = node.OwnerDocument.CreateElement("Stage", node.NamespaceURI);
			node.AppendChild(xmlNode);
			stageNum = 0;
			return false;
		}
		if (!Stage.IsAllowedNamespace(xmlNode.NamespaceURI))
		{
			throw new InvalidOperationException();
		}
		string innerText = xmlNode.InnerText;
		return int.TryParse(innerText, out stageNum);
	}
}
