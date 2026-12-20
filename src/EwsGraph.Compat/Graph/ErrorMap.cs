using Microsoft.Exchange.WebServices.Data;
using Microsoft.Graph.Models.ODataErrors;
using Microsoft.Kiota.Abstractions;

namespace EwsGraph.Compat.Graph;

internal static class ErrorMap
{
    public static Exception ToEws(Exception e)
    {
        switch (e)
        {
            case AggregateException { InnerExceptions.Count: 1 } a: return ToEws(a.InnerException!);
            case ServiceLocalException or ServiceRemoteException: return e;
            case ODataError o:
            {
                var code = o.Error?.Code ?? "";
                var msg = o.Error?.Message ?? o.Message;
                return new ServiceResponseException(Map(code, o.ResponseStatusCode), msg, code, o.ResponseStatusCode, o);
            }
            case ApiException api:
                return new ServiceResponseException(Map("", api.ResponseStatusCode), api.Message, null, api.ResponseStatusCode, api);
            case HttpRequestException or TaskCanceledException:
                return new ServiceRequestException("The request failed. " + e.Message, e);
            default: return e;
        }
    }

    private static ServiceError Map(string code, int status)
    {
        if (Enum.TryParse<ServiceError>(code, out var direct)) return direct;
        return (code, status) switch
        {
            ("ErrorInvalidUser" or "MailboxNotEnabledForRESTAPI", _) => ServiceError.ErrorNonExistentMailbox,
            ("ResourceNotFound", _) or (_, 404) => ServiceError.ErrorItemNotFound,
            ("ApplicationThrottled" or "TooManyRequests", _) or (_, 429) or (_, 503) => ServiceError.ErrorServerBusy,
            (_, 401) or (_, 403) => ServiceError.ErrorAccessDenied,
            (_, 400) => ServiceError.ErrorInvalidRequest,
            (_, 504) => ServiceError.ErrorTimeoutExpired,
            _ => ServiceError.ErrorInternalServerError,
        };
    }
}
