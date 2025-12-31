using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(BuildAssignmentsXmlActivityValidator))]
[ToolboxItem(typeof(ActivityToolboxItem))]
public class BuildAssignmentsXmlActivity : Activity
{
	public static readonly DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(BuildAssignmentsXmlActivity));

	public static readonly DependencyProperty ValueProperty = DependencyProperty.Register("Value", typeof(string), typeof(BuildAssignmentsXmlActivity));

	public static readonly DependencyProperty ReturnValueProperty = DependencyProperty.Register("ReturnValue", typeof(string), typeof(BuildAssignmentsXmlActivity));

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription(SR.Ids.ContextDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public WorkflowContext __Context
	{
		get
		{
			return (WorkflowContext)GetValue(__ContextProperty);
		}
		set
		{
			SetValue(__ContextProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription(SR.Ids.BuildAssignmentInputDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string Value
	{
		get
		{
			return (string)GetValue(ValueProperty);
		}
		set
		{
			SetValue(ValueProperty, value);
		}
	}

	[SRDescription(SR.Ids.ReturnValueDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string ReturnValue
	{
		get
		{
			return (string)GetValue(ReturnValueProperty);
		}
		set
		{
			SetValue(ReturnValueProperty, value);
		}
	}

	private static void ExtractAnyInnerPerson(ref XmlNode personNode)
	{
		XmlNode xmlNode = personNode.SelectSingleNode("*[local-name()='AccountId']");
		if (xmlNode == null)
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		StringReader stringReader = null;
		try
		{
			stringReader = new StringReader(string.Format(CultureInfo.InvariantCulture, "<people>{0}</people>", new object[1] { xmlNode.InnerText }));
			using (XmlReader reader = XmlReader.Create(stringReader))
			{
				stringReader = null;
				xmlDocument.Load(reader);
			}
			XmlNodeList xmlNodeList = xmlDocument.SelectNodes("//*[local-name()='Person']");
			if (xmlNodeList.Count <= 0)
			{
				return;
			}
			XmlNode parentNode = personNode.ParentNode;
			XmlNode xmlNode2 = null;
			foreach (XmlNode item in xmlNodeList)
			{
				XmlNode xmlNode4 = personNode.Clone();
				xmlNode4.InnerXml = item.InnerXml;
				parentNode.InsertBefore(xmlNode4, personNode);
				if (xmlNode2 == null)
				{
					xmlNode2 = xmlNode4;
				}
			}
			parentNode.RemoveChild(personNode);
			personNode = xmlNode2;
		}
		catch (XmlException)
		{
		}
	}

	private static string SplitPersonNodesIfRequired(string assignmentsXml, WorkflowContext context)
	{
		if (string.IsNullOrEmpty(assignmentsXml))
		{
			return string.Empty;
		}
		XmlDocument xmlDocument = new XmlDocument();
		StringReader stringReader = null;
		try
		{
			stringReader = new StringReader(assignmentsXml);
			using (XmlTextReader xmlTextReader = new XmlTextReader(stringReader))
			{
				stringReader = null;
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			XmlNode xmlNode = xmlDocument.SelectSingleNode("//*[local-name()='Assignment']");
			while (xmlNode != null)
			{
				if (xmlNode.LocalName != "Assignment")
				{
					xmlNode = xmlNode.NextSibling;
					continue;
				}
				XmlNode personNode = xmlNode.SelectSingleNode("*[local-name()='Assignee']/*[local-name()='Person']");
				while (personNode != null)
				{
					if (personNode.LocalName != "Person")
					{
						personNode = personNode.NextSibling;
						continue;
					}
					ExtractAnyInnerPerson(ref personNode);
					XmlNode xmlNode2 = personNode;
					XmlNode xmlNode3 = personNode.SelectSingleNode("*[local-name()='AccountId']");
					if (xmlNode3 != null)
					{
						string text = xmlNode3.InnerText.Trim();
						if (text.Contains(";#"))
						{
							text = Helper.MultiLoginNameSemicolon(context, text);
						}
						if (text.Contains(";"))
						{
							string[] array = text.Split(new string[1] { ";" }, StringSplitOptions.RemoveEmptyEntries);
							int i;
							for (i = 0; i < array.Length; i++)
							{
								if (!string.IsNullOrEmpty(array[i]))
								{
									xmlNode3.InnerText = array[i];
									break;
								}
							}
							for (int j = i + 1; j < array.Length; j++)
							{
								if (!string.IsNullOrEmpty(array[j]))
								{
									XmlNode xmlNode4 = personNode.Clone();
									xmlNode2 = personNode.ParentNode.InsertAfter(xmlNode4, xmlNode2);
									XmlNode xmlNode5 = xmlNode4.SelectSingleNode("*[local-name()='AccountId']");
									xmlNode5.InnerText = array[j];
								}
							}
						}
					}
					personNode = xmlNode2.NextSibling;
				}
				xmlNode = xmlNode.NextSibling;
			}
		}
		catch (XmlException ex)
		{
			ULS.SendExceptionTag(1701327154u, ULSCat.msoulscat_DLC_Workflow, ex, "Wrong AssignmentsXml : " + assignmentsXml);
			return assignmentsXml;
		}
		finally
		{
			if (stringReader != null)
			{
				stringReader.Close();
				stringReader = null;
			}
		}
		return xmlDocument.InnerXml;
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		string returnValue = string.Empty;
		string value = Value;
		if (!string.IsNullOrEmpty(value))
		{
			value = value.Replace("\\", "\\\\");
			returnValue = Helper.DynamicStringForXml(__Context, context.Activity, value);
			returnValue = SplitPersonNodesIfRequired(returnValue, __Context);
		}
		ReturnValue = returnValue;
		return ActivityExecutionStatus.Closed;
	}
}
