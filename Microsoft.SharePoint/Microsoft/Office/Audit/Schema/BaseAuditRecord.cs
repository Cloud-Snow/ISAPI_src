using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Audit.Schema;

[DataContract]
public abstract class BaseAuditRecord : IExtensibleDataObject, IVerifiable
{
	[DataMember(IsRequired = true)]
	public Guid Id { get; set; }

	[DataMember(IsRequired = true)]
	public AuditLogRecordType RecordType { get; set; }

	[DataMember(IsRequired = true)]
	public DateTime CreationTime { get; set; }

	[DataMember(EmitDefaultValue = false, IsRequired = true)]
	public string Operation { get; set; }

	[DataMember(IsRequired = true)]
	public Guid OrganizationId { get; set; }

	[DataMember(IsRequired = true)]
	public UserType UserType { get; set; }

	[DataMember(EmitDefaultValue = false, IsRequired = true)]
	public string UserKey { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string Workload { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string ResultStatus { get; set; }

	ExtensionDataObject IExtensibleDataObject.ExtensionData { get; set; }

	public virtual void Visit(IAuditRecordVisitor visitor)
	{
		throw new NotImplementedException("'Visit' method");
	}

	private void Ctor()
	{
		Id = CombGuidGenerator.NewGuid();
		CreationTime = DateTime.UtcNow;
	}

	protected BaseAuditRecord()
	{
		Ctor();
	}

	public virtual void Initialize()
	{
	}

	public virtual void Validate()
	{
		if (!Enum.IsDefined(typeof(AuditLogRecordType), RecordType))
		{
			throw new InvalidEnumValueException("BaseAuditRecord", "RecordType", RecordType);
		}
		if (string.IsNullOrEmpty(Operation))
		{
			throw new ExpectedValueException("BaseAuditRecord", "Operation");
		}
		if (!Enum.IsDefined(typeof(UserType), UserType))
		{
			throw new InvalidEnumValueException("BaseAuditRecord", "UserType", UserType);
		}
		if (string.IsNullOrEmpty(UserKey))
		{
			throw new ExpectedValueException("BaseAuditRecord", "UserKey");
		}
	}
}
