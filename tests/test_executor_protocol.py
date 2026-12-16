"""Jupyter shell replies must not discard later IOPub output."""
import asyncio
import json
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from code_exec_docker.jupyter import JupyterKernel


class ExecutorProtocolTests(unittest.TestCase):
    def test_execute_reply_before_stdout_waits_for_iopub_idle(self):
        class Socket:
            def write_message(self, value):
                self.identity = json.loads(value)['header']['msg_id']
                self.messages = [dict(msg_type='execute_reply', content=dict(status='ok')),
                                 dict(msg_type='stream', content=dict(text='SENTINEL\n')),
                                 dict(msg_type='status', content=dict(execution_state='idle'))]

            async def read_message(self):
                message = self.messages.pop(0)
                message['parent_header'] = dict(msg_id=self.identity)
                return json.dumps(message)

        kernel = JupyterKernel('unused', 'protocol_test')
        kernel.ws = Socket()
        self.assertEqual(asyncio.run(kernel.execute('print("SENTINEL")')), 'SENTINEL\n')


if __name__ == '__main__':
    unittest.main()
