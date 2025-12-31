using System.Threading;
using System.Xml;
using System.Xml.XPath;
using Microsoft.SharePoint.Dsp;

namespace Microsoft.SharePoint.WebControls;

internal class DataSourceState
{
	public IDataSourceConsumer _dataSource;

	public ManualResetEvent _manualEvent;

	public int _index;

	public XPathNavigator[] _aggregateNavigators;

	public XmlDocument[] _xmlDocuments;

	public ResultContentType _eQueryType;

	public DataSourceState(IDataSourceConsumer dataSource, ManualResetEvent manualEvent, int index, XPathNavigator[] aggregateNavigator)
	{
		_dataSource = dataSource;
		_manualEvent = manualEvent;
		_index = index;
		_aggregateNavigators = aggregateNavigator;
	}

	public DataSourceState(IDataSourceConsumer dataSource, ManualResetEvent manualEvent, int index, ResultContentType eQueryType, XmlDocument[] xmlDocuments)
	{
		_dataSource = dataSource;
		_manualEvent = manualEvent;
		_index = index;
		_eQueryType = eQueryType;
		_xmlDocuments = xmlDocuments;
	}
}
