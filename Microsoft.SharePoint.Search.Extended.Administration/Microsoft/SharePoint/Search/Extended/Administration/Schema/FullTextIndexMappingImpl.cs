using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class FullTextIndexMappingImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, FullTextIndexMapping
{
	private readonly string fullTextIndexName;

	private readonly string managedPropertyName;

	private int importanceLevel;

	public int ImportanceLevel => importanceLevel;

	public ManagedProperty ManagedProperty
	{
		get
		{
			ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.GetManagedProperty(managedPropertyName));
			return new ManagedPropertyImpl(dto, serviceLocator);
		}
	}

	public FullTextIndex FullTextIndex
	{
		get
		{
			FullTextIndexDTO dto = interceptor.Execute(() => base.Service.GetFullTextIndex(fullTextIndexName));
			return new FullTextIndexImpl(dto, serviceLocator);
		}
	}

	public FullTextIndexMappingImpl(string managedPropertyName, string fullTextIndexName, int importanceLevel, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		this.managedPropertyName = managedPropertyName;
		this.fullTextIndexName = fullTextIndexName;
		this.importanceLevel = importanceLevel;
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteFullTextIndexMapping(new FullTextIndexMappingDTO(managedPropertyName, fullTextIndexName, importanceLevel));
		});
	}

	public override bool Equals(object obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.GetType() != typeof(FullTextIndexMappingImpl))
		{
			return false;
		}
		return Equals((FullTextIndexMappingImpl)obj);
	}

	public bool Equals(FullTextIndexMappingImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (object.Equals(obj.fullTextIndexName, fullTextIndexName) && object.Equals(obj.managedPropertyName, managedPropertyName))
		{
			return obj.importanceLevel == importanceLevel;
		}
		return false;
	}

	public override int GetHashCode()
	{
		int num = ((fullTextIndexName != null) ? fullTextIndexName.GetHashCode() : 0);
		num = (num * 397) ^ ((managedPropertyName != null) ? managedPropertyName.GetHashCode() : 0);
		return (num * 397) ^ importanceLevel;
	}
}
