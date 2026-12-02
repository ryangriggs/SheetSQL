using System.Collections.Concurrent;

namespace SheetSql.ExcelBridge;

public sealed class StaDispatcher : IDisposable
{
    private readonly BlockingCollection<IWorkItem> _queue = [];
    private readonly Thread _thread;
    private bool _disposed;

    public StaDispatcher()
    {
        _thread = new Thread(Run)
        {
            IsBackground = true,
            Name = "SheetSQL Excel STA"
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
    }

    public Task<T> InvokeAsync<T>(Func<T> action)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        ArgumentNullException.ThrowIfNull(action);
        var item = new WorkItem<T>(action);
        _queue.Add(item);
        return item.Task;
    }

    private void Run()
    {
        foreach (var item in _queue.GetConsumingEnumerable())
        {
            item.Execute();
        }
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        _queue.CompleteAdding();
        var stopped = Thread.CurrentThread == _thread || _thread.Join(TimeSpan.FromSeconds(2));
        if (stopped)
        {
            _queue.Dispose();
        }
    }

    private interface IWorkItem
    {
        void Execute();
    }

    private sealed class WorkItem<T>(Func<T> action) : IWorkItem
    {
        private readonly TaskCompletionSource<T> _completion = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public Task<T> Task => _completion.Task;

        public void Execute()
        {
            try
            {
                _completion.SetResult(action());
            }
            catch (Exception exception)
            {
                _completion.SetException(exception);
            }
        }
    }
}
