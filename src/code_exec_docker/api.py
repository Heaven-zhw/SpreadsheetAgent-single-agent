import os
import time
import json
import signal
import logging
import argparse
import tornado.ioloop
import tornado.web
import tornado.httpserver
import asyncio
from collections import namedtuple
from docker.errors import NotFound
from jupyter import JupyterKernel, JupyterGatewayDocker

logging.basicConfig(level=logging.INFO)

JupyterKernelWrapper = JupyterGatewayDocker
logging.info("Using Docker as the backend for JupyterGateway")

# Global data structure to map convid to (JupyterKernelWrapper, JupyterKernel)
JupyterKernelType = namedtuple("JupyterKernelType", [
    "kernel_wrapper",
    "kernel",
    "last_access_time"
])

async def close_kernel(app, convid):
    """Close a session once; keep failed container cleanup available for retry."""
    if convid in app.closing_kernels:
        await asyncio.shield(app.closing_kernels[convid])
        return
    entry = app.conv_id_to_kernel.get(convid)
    if entry is None:
        return

    async def close_entry():
        try:
            kernel = entry.kernel
            if kernel.heartbeat_callback:
                kernel.heartbeat_callback.stop()
                kernel.heartbeat_callback = None
            if kernel.ws:
                kernel.ws.close()
                kernel.ws = None

            # Stopping the gateway also terminates its Python kernel. AutoRemove
            # deletes the container; an already removed container is harmless.
            try:
                await asyncio.to_thread(
                    entry.kernel_wrapper.__exit__, None, None, None
                )
            except NotFound:
                pass
            entry.kernel_wrapper.client.close()
            if app.conv_id_to_kernel.get(convid) is entry:
                app.conv_id_to_kernel.pop(convid, None)
            logging.info("Kernel closed for conversation %s", convid)
        finally:
            app.closing_kernels.pop(convid, None)

    task = asyncio.create_task(close_entry())
    app.closing_kernels[convid] = task
    await asyncio.shield(task)


async def async_cleanup_kernels(app, force=False):
    # Inspect and update session bookkeeping on the event loop, including when
    # explicit /close requests arrive during an idle cleanup pass.
    for convid, entry in list(app.conv_id_to_kernel.items()):
        if app.conv_id_to_kernel.get(convid) is not entry:
            continue
        if not force and (entry.last_access_time is None or
                          time.time() - entry.last_access_time <= 10 * 60):
            continue
        try:
            await close_kernel(app, convid)
        except Exception:
            logging.exception("Failed to close conversation %s", convid)

class ExecuteHandler(tornado.web.RequestHandler):
    async def post(self):
        data = json.loads(self.request.body)
        convid = data.get("convid")
        mount_dir = data.get("mount_dir", "runs")
        code = data.get("code")

        if convid in self.application.closing_kernels:
            raise tornado.web.HTTPError(409, reason="Session is closing")

        # Create a new kernel if not exist
        new_kernel = False

        conv_id_to_kernel = self.application.conv_id_to_kernel
        if convid not in conv_id_to_kernel:
            kernel_wrapper = JupyterKernelWrapper(
                name=convid,
                mount_dir=mount_dir
            )
            url_suffix = kernel_wrapper.__enter__()
            if os.environ.get("DEBUG", False):
                logging.info(f"Kernel URL: {url_suffix}")
            kernel = JupyterKernel(url_suffix, convid)
            await kernel.initialize()
            conv_id_to_kernel[convid] = JupyterKernelType(
                kernel_wrapper,
                kernel,
                None
            )
            new_kernel = True
            logging.info(f"Kernel created for conversation {convid}")

        # Update last access time
        kernel_access_time = time.time()
        conv_id_to_kernel[convid] = conv_id_to_kernel[convid]._replace(
            last_access_time=kernel_access_time
        )

        # Execute the code
        kernel: JupyterKernel = conv_id_to_kernel[convid].kernel
        result = await kernel.execute(code)

        self.write(json.dumps({
            "result": result,
            "new_kernel_created": new_kernel
        }))


class CloseHandler(tornado.web.RequestHandler):
    async def post(self):
        data = json.loads(self.request.body)
        convid = data.get("convid")
        if not isinstance(convid, str) or not convid:
            raise tornado.web.HTTPError(400, reason="convid is required")
        await close_kernel(self.application, convid)
        self.write({"closed": True})


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=8000)
    args = parser.parse_args()

    app = tornado.web.Application([
        (r"/execute", ExecuteHandler),
        (r"/close", CloseHandler),
        # Add other routes here
    ])
    app.conv_id_to_kernel = {}
    app.closing_kernels = {}
    
    # Wrap cleanup_kernels to pass the app object
    periodic_cleanup = tornado.ioloop.PeriodicCallback(
        lambda: asyncio.create_task(async_cleanup_kernels(app)),
        int(os.environ.get("CLEANUP_TIMEOUT_MS", 300000))
    )
    periodic_cleanup.start()

    # Setup signal handler
    async def shutdown():
        logging.info("Received SIGINT, cleaning up...")
        await async_cleanup_kernels(app, force=True)
        tornado.ioloop.IOLoop.current().stop()
        logging.info("Cleanup complete, shutting down.")

    signal.signal(
        signal.SIGINT,
        lambda signum, frame: tornado.ioloop.IOLoop.current().add_callback_from_signal(shutdown)
    )
    server = tornado.httpserver.HTTPServer(app)
    server.listen(args.port)
    tornado.ioloop.IOLoop.current().start()
