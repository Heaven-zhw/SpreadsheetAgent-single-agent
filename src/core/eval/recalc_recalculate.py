"""Run with LibreOffice's bundled Python (or system Python with python3-uno).

Load links in NO_UPDATE mode, disable macros, and explicitly calculate/save a
copy. Each invocation owns its office process and private user profile.
"""
import argparse
import os
import json
import sys
from pathlib import Path
import subprocess
import time
import uuid

import uno
import unohelper
from com.sun.star.task import XInteractionHandler


class AbortDialogs(unohelper.Base, XInteractionHandler):
    def handle(self, request):
        for continuation in request.getContinuations():
            abort = continuation.queryInterface(uno.getTypeByName('com.sun.star.task.XInteractionAbort'))
            if abort:
                abort.select()
                return


def properties(**values):
    result = []
    for name, value in values.items():
        prop = uno.createUnoStruct('com.sun.star.beans.PropertyValue')
        prop.Name, prop.Value = name, value
        result.append(prop)
    return tuple(result)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--soffice', required=True)
    parser.add_argument('--outdir')
    parser.add_argument('--profile', required=True)
    parser.add_argument('--serve', action='store_true', help='Reuse the office process for serialized copy recalculation')
    parser.add_argument('source', nargs='?')
    args = parser.parse_args()
    pipe = 'recalc_' + uuid.uuid4().hex
    environment = dict(os.environ, MAX_CONCURRENCY='1', OMP_NUM_THREADS='1', OPENBLAS_NUM_THREADS='1')
    process = subprocess.Popen([
        args.soffice, '-env:UserInstallation=' + Path(args.profile).resolve().as_uri(),
        '--headless', '--norestore', '--nodefault', '--nofirststartwizard',
        '--accept=pipe,name=' + pipe + ';urp;StarOffice.ServiceManager',
    ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=environment)
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
        deadline = time.monotonic() + 60
        while True:
            try:
                context = resolver.resolve('uno:pipe,name=' + pipe + ';urp;StarOffice.ComponentContext')
                break
            except Exception:
                if time.monotonic() > deadline or process.poll() is not None:
                    raise RuntimeError('LibreOffice UNO startup failed')
                time.sleep(0.1)
        desktop = context.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', context)

        def recalculate(source, outdir):
            document = desktop.loadComponentFromURL(Path(source).resolve().as_uri(), '_blank', 0, properties(
                Hidden=True, ReadOnly=False, UpdateDocMode=0, MacroExecutionMode=0,
                InteractionHandler=AbortDialogs(),
            ))
            if document is None:
                raise RuntimeError('LibreOffice could not open workbook without interaction')
            try:
                document.calculateAll()
                output = Path(outdir).resolve() / 'workbook.xlsx'
                document.storeAsURL(output.as_uri(), properties(FilterName='Calc MS Excel 2007 XML', Overwrite=True))
            finally:
                document.close(True)

        if args.serve:
            print('READY', flush=True)
            for line in sys.stdin:
                request = json.loads(line)
                try:
                    recalculate(request['source'], request['outdir'])
                    print(json.dumps({'ok': True}), flush=True)
                except Exception as exc:
                    print(json.dumps({'ok': False, 'error': str(exc)}), flush=True)
        else:
            if not args.source or not args.outdir:
                parser.error('source and --outdir are required unless --serve is used')
            recalculate(args.source, args.outdir)
        desktop.terminate()
    finally:
        if process.poll() is None:
            process.terminate()
        try:
            process.wait(timeout=5)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait(timeout=5)


if __name__ == '__main__':
    main()
