namespace Microsoft.Exchange.WebServices.Data;

public class ServiceLocalException : Exception
{
    public ServiceLocalException() { }
    public ServiceLocalException(string message) : base(message) { }
    public ServiceLocalException(string message, Exception inner) : base(message, inner) { }
}

public class ServiceValidationException : ServiceLocalException
{
    public ServiceValidationException(string message) : base(message) { }
}

public class ServiceVersionException : ServiceLocalException
{
    public ServiceVersionException(string message) : base(message) { }
}

public sealed class ServiceObjectPropertyException : ServiceLocalException
{
    internal ServiceObjectPropertyException(string message, PropertyDefinitionBase definition) : base(message) { PropertyDefinition = definition; }
    public PropertyDefinitionBase PropertyDefinition { get; }
}

public class ServiceRemoteException : Exception
{
    public ServiceRemoteException(string message) : base(message) { }
    public ServiceRemoteException(string message, Exception? inner) : base(message, inner) { }
}

public class ServiceRequestException : ServiceRemoteException
{
    public ServiceRequestException(string message, Exception? inner = null) : base(message, inner) { }
}

public class ServiceResponseException : ServiceRemoteException
{
    internal ServiceResponseException(ServiceError code, string message, string? graphCode, int httpStatus, Exception? inner)
        : base(message, inner) { ErrorCode = code; GraphErrorCode = graphCode; HttpStatusCode = httpStatus; }

    public ServiceError ErrorCode { get; }
    /// <summary>Original Microsoft Graph error code (shim addition, null for local errors).</summary>
    public string? GraphErrorCode { get; }
    /// <summary>HTTP status Graph returned (shim addition).</summary>
    public int HttpStatusCode { get; }
}
