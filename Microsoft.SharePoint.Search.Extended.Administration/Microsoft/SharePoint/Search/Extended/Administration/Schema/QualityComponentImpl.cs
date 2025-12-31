using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class QualityComponentImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, QualityComponent
{
	private readonly string ManagedPropertyName;

	private readonly long RankProfileId;

	public ManagedProperty ManagedPropertyReference
	{
		get
		{
			ManagedPropertyDTO dto = interceptor.Execute(() => base.Service.GetManagedProperty(ManagedPropertyName));
			return new ManagedPropertyImpl(dto, serviceLocator);
		}
	}

	public int Weight { get; set; }

	public QualityComponentImpl(long RankProfileId, QualityComponentDTO dto, ServiceLocator<SchemaService> client)
		: base(client)
	{
		Weight = dto.Weight;
		ManagedPropertyName = dto.ManagedPropertyName;
		this.RankProfileId = RankProfileId;
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateQualityComponent(RankProfileId, new QualityComponentDTO(Weight, ManagedPropertyName));
		});
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteQualityComponent(RankProfileId, new QualityComponentDTO(Weight, ManagedPropertyName));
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
		if (obj.GetType() != typeof(QualityComponentImpl))
		{
			return false;
		}
		return Equals((QualityComponentImpl)obj);
	}

	public bool Equals(QualityComponentImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (object.Equals(obj.ManagedPropertyName, ManagedPropertyName) && obj.RankProfileId == RankProfileId)
		{
			return obj.Weight == Weight;
		}
		return false;
	}

	public override int GetHashCode()
	{
		int num = ((ManagedPropertyName != null) ? ManagedPropertyName.GetHashCode() : 0);
		num = (num * 397) ^ RankProfileId.GetHashCode();
		return (num * 397) ^ Weight;
	}
}
