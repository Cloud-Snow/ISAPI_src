using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SchemaContext : IDisposable
{
	private ServiceLocator<SchemaService> locator;

	private Microsoft.SharePoint.Search.Extended.Administration.Schema.Schema schema;

	public static string DefaultServiceEndpointName => "schemaClient";

	public Microsoft.SharePoint.Search.Extended.Administration.Schema.Schema Schema
	{
		get
		{
			if (schema == null)
			{
				schema = new SchemaImpl(locator);
			}
			return schema;
		}
	}

	public SchemaContext()
	{
		locator = new ServiceLocator<SchemaService>(DefaultServiceEndpointName);
	}

	public SchemaContext(string clientEndpointName)
	{
		locator = new ServiceLocator<SchemaService>(clientEndpointName);
	}

	public SchemaContext(Configuration config)
	{
		locator = new ServiceLocator<SchemaService>(config, DefaultServiceEndpointName);
	}

	public SchemaContext(Configuration config, string endPointName)
	{
		locator = new ServiceLocator<SchemaService>(config, endPointName);
	}

	public SchemaContext(string configFile, string endPointName)
	{
		locator = new ServiceLocator<SchemaService>(configFile, endPointName);
	}

	public void Dispose()
	{
		if (locator != null)
		{
			locator.Dispose();
		}
	}
}
