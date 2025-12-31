using System.Collections;
using System.IO;
using System.Text;
using System.Xml;
using Microsoft.SharePoint.Dsp;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.WebControls;

internal abstract class MergedDataSource : IDataSourceConsumer
{
	protected ArrayList _dataSources = new ArrayList();

	protected MergeType _mergeType;

	protected AggregateXPathNavigator _aggregateNavigator;

	public int DataSourceCount => _dataSources.Count;

	public override bool ShowSampleData
	{
		get
		{
			return false;
		}
		set
		{
			for (int i = 0; i < DataSourceCount; i++)
			{
				ISampleData dataSource = GetDataSource(i);
				if (dataSource != null)
				{
					dataSource.ShowSampleData = value;
				}
			}
		}
	}

	protected AggregateXPathNavigator AggregateNavigator
	{
		get
		{
			if (_aggregateNavigator == null)
			{
				if (DataSourceCount <= 1)
				{
					IDataSourceConsumer.ThrowGenericException();
				}
				string[] array = new string[DataSourceCount];
				for (int i = 0; i < DataSourceCount; i++)
				{
					array[i] = GetDataSource(i).SourceName;
				}
				_aggregateNavigator = new AggregateXPathNavigator("source", array, base.HasSeparateRoot);
			}
			return _aggregateNavigator;
		}
	}

	public void AddDataSource(IDataSourceConsumer dataSource)
	{
		_dataSources.Add(dataSource);
	}

	public IDataSourceConsumer GetDataSource(int index)
	{
		if (index >= _dataSources.Count || index < 0)
		{
			IDataSourceConsumer.ThrowGenericException();
		}
		return (IDataSourceConsumer)_dataSources[index];
	}

	protected XmlDocument GetXmlDomSkeleton(ResultContentType eQueryType)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (eQueryType != ResultContentType.DataOnly)
		{
			stringBuilder.Append("<dsQueryResponse status=\"success\">\n");
			stringBuilder.Append("<xs:schema xmlns:xs=\"http://www.w3.org/2001/XMLSchema\" ");
			stringBuilder.Append("xmlns:msdata=\"urn:schemas-microsoft-com:xml-msdata\"/>");
		}
		else
		{
			stringBuilder.Append("<dsQueryResponse status=\"success\">\n");
		}
		stringBuilder.Append("</dsQueryResponse>");
		StringReader input = new StringReader(stringBuilder.ToString());
		XmlTextReader reader = new XmlTextReader(input);
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.Load(reader);
		return xmlDocument;
	}

	protected XmlDocument MergeXmlDocument(ResultContentType eQueryType)
	{
		XmlDocument xmlDomSkeleton = GetXmlDomSkeleton(eQueryType);
		XmlNode documentElement = xmlDomSkeleton.DocumentElement;
		XmlNode xmlNode = ((eQueryType != ResultContentType.DataOnly) ? xmlDomSkeleton.DocumentElement.FirstChild : null);
		if (eQueryType != ResultContentType.SchemaOnly)
		{
			XmlDocument xmlDocument = new XmlDocument();
			XmlReader reader = XmlReader.Create(GetXMLMemoryStream());
			xmlDocument.Load(reader);
			foreach (XmlNode childNode in xmlDocument.DocumentElement.ChildNodes)
			{
				XmlNode newChild = xmlDomSkeleton.ImportNode(childNode, deep: true);
				documentElement.AppendChild(newChild);
			}
		}
		if (eQueryType != ResultContentType.DataOnly && xmlNode != null)
		{
			for (int i = 0; i < DataSourceCount; i++)
			{
				XmlDocument nthXmlDocument = GetNthXmlDocument(i, ResultContentType.SchemaOnly);
				if (nthXmlDocument == null || nthXmlDocument.DocumentElement == null || nthXmlDocument.DocumentElement.FirstChild == null || nthXmlDocument.DocumentElement.FirstChild.LocalName != "schema")
				{
					continue;
				}
				XmlNode xmlNode2 = xmlNode;
				if (base.HasSeparateRoot)
				{
					XmlNode newChild2 = xmlDomSkeleton.CreateNode(XmlNodeType.Element, "x", "element", "http://www.w3.org/2001/XMLSchema");
					xmlNode2 = xmlNode2.AppendChild(newChild2);
					XmlAttribute xmlAttribute = xmlDomSkeleton.CreateAttribute("name");
					xmlAttribute.Value = GetDataSource(i).SourceName;
					xmlNode2.Attributes.SetNamedItem(xmlAttribute);
					XmlNode newChild3 = xmlDomSkeleton.CreateNode(XmlNodeType.Element, "x", "complexType", "http://www.w3.org/2001/XMLSchema");
					xmlNode2 = xmlNode2.AppendChild(newChild3);
					XmlNode newChild4 = xmlDomSkeleton.CreateNode(XmlNodeType.Element, "x", "sequence", "http://www.w3.org/2001/XMLSchema");
					xmlNode2 = xmlNode2.AppendChild(newChild4);
				}
				foreach (XmlNode childNode2 in nthXmlDocument.DocumentElement.FirstChild.ChildNodes)
				{
					XmlNode newChild5 = xmlDomSkeleton.ImportNode(childNode2, deep: true);
					xmlNode2.AppendChild(newChild5);
				}
			}
		}
		return xmlDomSkeleton;
	}

	protected abstract XmlDocument GetNthXmlDocument(int nIndex, ResultContentType eQueryType);
}
