using System.Security.Permissions;
using System.Xml.Xsl;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ArgumentClassWrapper
{
	private XsltArgumentList _xmlArguments;

	private XsltArgumentList _xslArguments;

	private bool _xmlMode;

	internal XsltArgumentList XmlArguments => _xmlArguments;

	internal XsltArgumentList XslArguments => _xslArguments;

	/// <summary>Causes the <see cref="T:Microsoft.SharePoint.WebPartPages.ArgumentClassWrapper" /> object to use an underlying System.Xml.Xsl.XsltArgumentList object. </summary>
	public void SetXmlMode()
	{
		_xmlMode = true;
		_xmlArguments = new XsltArgumentList();
	}

	/// <summary>Causes the <see cref="T:Microsoft.SharePoint.WebPartPages.ArgumentClassWrapper" /> object to use an underlying System.Xml.Xsl.XsltArgumentList. </summary>
	public void SetXslMode()
	{
		_xslArguments = new XsltArgumentList();
	}

	private void AddParam(XsltArgumentList argumentList, string name, string namespaceUri, object parameter)
	{
		if (argumentList.GetParam(name, namespaceUri) != null)
		{
			argumentList.RemoveParam(name, namespaceUri);
		}
		argumentList.AddParam(name, namespaceUri, parameter);
	}

	/// <summary>Gets the underlying System.Xml.Xsl.XslArgumentList object.</summary>
	public XsltArgumentList GetXmlArguments()
	{
		if (_xmlMode)
		{
			return _xmlArguments;
		}
		return null;
	}

	/// <summary>Gets the underlying System.Xml.Xsl.XsltArgumentList object.</summary>
	public XsltArgumentList GetXsltArguments()
	{
		if (!_xmlMode)
		{
			return _xslArguments;
		}
		return null;
	}

	/// <param name="namespaceURI"></param>
	/// <param name="value"></param>
	public void AddExtensionObject(string namespaceURI, object value)
	{
		if (_xmlArguments != null)
		{
			_xmlArguments.AddExtensionObject(namespaceURI, value);
		}
		if (_xslArguments != null)
		{
			_xslArguments.AddExtensionObject(namespaceURI, value);
		}
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.AddParameter.</summary>
	/// <param name="localName"></param>
	/// <param name="namespaceURI"></param>
	/// <param name="value"></param>
	public void AddParameter(string localName, string namespaceURI, object value)
	{
		if (_xmlArguments != null)
		{
			AddParam(_xmlArguments, localName, namespaceURI, value);
		}
		if (_xslArguments != null)
		{
			AddParam(_xslArguments, localName, namespaceURI, value);
		}
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.ClearExtensionObjects.</summary>
	public void ClearExtensionObjects()
	{
		if (_xmlArguments != null)
		{
			_xmlArguments.Clear();
		}
		if (_xslArguments != null)
		{
			_xslArguments.Clear();
		}
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.ClearParameters.</summary>
	public void ClearParameters()
	{
		if (_xmlArguments != null)
		{
			_xmlArguments.Clear();
		}
		if (_xslArguments != null)
		{
			_xslArguments.Clear();
		}
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.GetExtensionObject.</summary>
	/// <param name="namespaceURI"></param>
	public object GetExtensionObject(string namespaceURI)
	{
		if (_xmlArguments != null)
		{
			return _xmlArguments.GetExtensionObject(namespaceURI);
		}
		if (_xslArguments != null)
		{
			return _xslArguments.GetExtensionObject(namespaceURI);
		}
		return null;
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.GetParameter.</summary>
	/// <param name="localName"></param>
	/// <param name="namespaceURI"></param>
	public object GetParameter(string localName, string namespaceURI)
	{
		if (_xmlArguments != null)
		{
			return _xmlArguments.GetParam(localName, namespaceURI);
		}
		if (_xslArguments != null)
		{
			return _xslArguments.GetParam(localName, namespaceURI);
		}
		return null;
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.RemoveExtensionObject.</summary>
	/// <param name="namespaceURI"></param>
	public void RemoveExtensionObject(string namespaceURI)
	{
		if (_xmlArguments != null)
		{
			_xmlArguments.RemoveExtensionObject(namespaceURI);
		}
		if (_xslArguments != null)
		{
			_xslArguments.RemoveExtensionObject(namespaceURI);
		}
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.RemoveParameter. </summary>
	/// <param name="localName"></param>
	/// <param name="namespaceURI"></param>
	public void RemoveParameter(string localName, string namespaceURI)
	{
		if (_xmlArguments != null)
		{
			_xmlArguments.RemoveParam(localName, namespaceURI);
		}
		if (_xslArguments != null)
		{
			_xslArguments.RemoveParam(localName, namespaceURI);
		}
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.SetExtensionObject.</summary>
	/// <param name="namespaceURI"></param>
	/// <param name="value"></param>
	public void SetExtensionObject(string namespaceURI, object value)
	{
		if (_xmlArguments != null)
		{
			_xmlArguments.RemoveExtensionObject(namespaceURI);
			_xmlArguments.AddExtensionObject(namespaceURI, value);
		}
		if (_xslArguments != null)
		{
			_xslArguments.RemoveExtensionObject(namespaceURI);
			_xslArguments.AddExtensionObject(namespaceURI, value);
		}
	}

	/// <summary>Wraps System.Xml.Xsl.XsltArgumentList.SetParameter.</summary>
	/// <param name="localName"></param>
	/// <param name="namespaceURI"></param>
	/// <param name="value"></param>
	public void SetParameter(string localName, string namespaceURI, object value)
	{
		if (_xmlArguments != null)
		{
			_xmlArguments.AddParam(localName, namespaceURI, value);
		}
		if (_xslArguments != null)
		{
			_xslArguments.AddParam(localName, namespaceURI, value);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.ArgumentClassWrapper" />class.</summary>
	public ArgumentClassWrapper()
	{
	}
}
