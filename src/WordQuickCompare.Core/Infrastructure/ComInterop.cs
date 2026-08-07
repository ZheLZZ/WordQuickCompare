using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;

namespace WordQuickCompare.Core.Infrastructure;

internal static class ComInterop
{
    private const int RpcCallRejected = unchecked((int)0x80010001);
    private const int RpcServerCallRetryLater = unchecked((int)0x8001010A);

    public static T Retry<T>(Func<T> operation, int attempts = 3)
    {
        for (var attempt = 1; ; attempt++)
        {
            try
            {
                return operation();
            }
            catch (COMException exception) when (IsOfficeBusy(exception) && attempt < attempts)
            {
                Thread.Sleep(200 * attempt);
            }
            catch (TargetInvocationException exception) when (
                exception.InnerException is COMException comException &&
                IsOfficeBusy(comException) &&
                attempt < attempts)
            {
                Thread.Sleep(200 * attempt);
            }
        }
    }

    public static void Retry(Action operation, int attempts = 3) =>
        Retry(() =>
        {
            operation();
            return true;
        }, attempts);

    public static object? GetProperty(object target, string name) =>
        target.GetType().InvokeMember(
            name,
            BindingFlags.GetProperty,
            binder: null,
            target,
            args: null,
            CultureInfo.InvariantCulture);

    public static void SetProperty(object target, string name, object? value) =>
        target.GetType().InvokeMember(
            name,
            BindingFlags.SetProperty,
            binder: null,
            target,
            new[] { value },
            CultureInfo.InvariantCulture);

    public static bool TrySetProperty(object? target, string name, object? value)
    {
        if (target is null)
        {
            return false;
        }

        try
        {
            SetProperty(target, name, value);
            return true;
        }
        catch (Exception exception) when (IsOptionalComFailure(exception))
        {
            return false;
        }
    }

    public static object? Invoke(object target, string name, params object?[] args) =>
        target.GetType().InvokeMember(
            name,
            BindingFlags.InvokeMethod,
            binder: null,
            target,
            args,
            CultureInfo.InvariantCulture);

    public static void SafeCloseDocument(ref object? document)
    {
        if (document is null)
        {
            return;
        }

        try
        {
            var documentToClose = document;
            Retry(() => Invoke(documentToClose, "Close", 0));
        }
        catch
        {
            // Cleanup must never hide the original compare error.
        }
        finally
        {
            FinalRelease(ref document);
        }
    }

    public static void SafeQuit(ref object? application)
    {
        if (application is null)
        {
            return;
        }

        try
        {
            var applicationToQuit = application;
            Retry(() => Invoke(applicationToQuit, "Quit", 0));
        }
        catch
        {
            // Best-effort cleanup only. Never terminate an Office process.
        }
    }

    public static void FinalRelease(ref object? value)
    {
        if (value is null)
        {
            return;
        }

        try
        {
            if (Marshal.IsComObject(value))
            {
                Marshal.FinalReleaseComObject(value);
            }
        }
        catch
        {
            // Releasing an already disconnected RCW is harmless here.
        }
        finally
        {
            value = null;
        }
    }

    public static bool IsOfficeBusy(Exception exception)
    {
        var comException = Unwrap(exception) as COMException;
        return comException?.HResult is RpcCallRejected or RpcServerCallRetryLater;
    }

    public static bool IsSignatureMismatch(Exception exception)
    {
        exception = Unwrap(exception);
        if (exception.GetType().FullName == "Microsoft.CSharp.RuntimeBinder.RuntimeBinderException")
        {
            return true;
        }

        if (exception is MissingMethodException or MissingMemberException or TargetParameterCountException)
        {
            return true;
        }

        if (exception is not COMException comException)
        {
            return false;
        }

        return comException.HResult is
            unchecked((int)0x80020003) or // DISP_E_MEMBERNOTFOUND
            unchecked((int)0x80020004) or // DISP_E_PARAMNOTFOUND
            unchecked((int)0x80020005) or // DISP_E_TYPEMISMATCH
            unchecked((int)0x8002000E);   // DISP_E_BADPARAMCOUNT
    }

    public static Exception Unwrap(Exception exception)
    {
        while (exception is TargetInvocationException { InnerException: not null } invocation)
        {
            exception = invocation.InnerException!;
        }

        return exception;
    }

    private static bool IsOptionalComFailure(Exception exception) =>
        exception is COMException or MissingMemberException or TargetInvocationException or ArgumentException;
}
