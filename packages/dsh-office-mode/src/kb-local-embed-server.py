#!/usr/bin/env python3
"""本地 embedding 服务（第一百零三轮；第一百二十一轮加 NumPy 后端）。

插件按需拉起这个进程，把 /v1/embeddings 当成 OpenAI 兼容端点调用；空闲超时自己
退出（退出前不需要父进程再做什么，父进程另有 taskkill 兜底）。

两个后端，协议完全一样：

- torch：transformers + torch，加载快不起来（Windows 上 import 两个包实测
  30–60 秒），峰值 RSS 450–520MB，但单条 256 token 只要 0.08–0.16 秒。
- numpy：不 import torch / transformers，直接用 tokenizers + safetensors + NumPy
  手写 BERT 前向。启动约 0.5 秒、RSS 约 125MB，代价是单条 0.18–0.65 秒（慢
  2–4 倍）。只支持 BERT 结构、CLS pooling、gelu、absolute 位置编码、safetensors
  权重；任一条不满足就自动退回 torch。

就绪约定：模型加载完、端口绑定后向 stdout 打一行
    DSH_LOCAL_EMBED_READY {"port": 12345, "dim": 512, "model": "bge-small-zh-v1.5", "backend": "numpy"}
插件等这一行；等不到就判启动失败。
"""
import argparse
import json
import os
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

READY_PREFIX = 'DSH_LOCAL_EMBED_READY '
MAX_BODY_BYTES = 8 * 1024 * 1024


def log(message):
    sys.stderr.write('[local-embed] %s\n' % message)
    sys.stderr.flush()


class TorchEmbedder:
    backend = 'torch'

    def __init__(self, model_dir, threads, max_length, batch_size):
        import torch
        from transformers import AutoModel, AutoTokenizer

        torch.set_num_threads(max(1, int(threads)))
        torch.set_grad_enabled(False)
        self._torch = torch
        self.tokenizer = AutoTokenizer.from_pretrained(model_dir)
        self.model = AutoModel.from_pretrained(model_dir)
        self.model.eval()
        self.max_length = max(16, int(max_length))
        self.batch_size = max(1, int(batch_size))
        self.dim = int(getattr(self.model.config, 'hidden_size', 0) or 0)
        self._lock = threading.Lock()

    def embed(self, texts):
        import torch

        vectors = []
        with self._lock:
            for start in range(0, len(texts), self.batch_size):
                batch = texts[start:start + self.batch_size]
                encoded = self.tokenizer(
                    batch,
                    padding=True,
                    truncation=True,
                    max_length=self.max_length,
                    return_tensors='pt',
                )
                with torch.no_grad():
                    hidden = self.model(**encoded).last_hidden_state[:, 0]
                normalized = torch.nn.functional.normalize(hidden.float(), p=2, dim=1)
                vectors.extend(normalized.tolist())
        return vectors


def _numpy_compatible(model_dir):
    """返回 (ok, reason)。只认能用手写前向精确复现的那一类 BERT。"""
    try:
        with open(os.path.join(model_dir, 'config.json'), 'r', encoding='utf-8') as handle:
            cfg = json.load(handle)
    except Exception as error:  # noqa: BLE001
        return False, '读不到 config.json：%s' % error
    if cfg.get('model_type') != 'bert':
        return False, '不是 BERT（model_type=%s）' % cfg.get('model_type')
    if cfg.get('position_embedding_type', 'absolute') != 'absolute':
        return False, '位置编码不是 absolute（%s）' % cfg.get('position_embedding_type')
    if cfg.get('hidden_act') != 'gelu':
        return False, '激活函数不是 gelu（%s）' % cfg.get('hidden_act')
    if not os.path.exists(os.path.join(model_dir, 'tokenizer.json')):
        return False, '没有 tokenizer.json，只有 vocab.txt'
    if not os.path.exists(os.path.join(model_dir, 'model.safetensors')):
        return False, '没有 model.safetensors（只有 pytorch_model.bin）'
    pooling = os.path.join(model_dir, '1_Pooling', 'config.json')
    if os.path.exists(pooling):
        try:
            with open(pooling, 'r', encoding='utf-8') as handle:
                pool_cfg = json.load(handle)
            if pool_cfg.get('pooling_mode_cls_token') is not True:
                return False, '池化不是 CLS'
            if pool_cfg.get('pooling_mode_mean_tokens') or pool_cfg.get('pooling_mode_max_tokens'):
                return False, '池化还带 mean/max，手写前向没有实现'
        except Exception as error:  # noqa: BLE001
            return False, '读不到池化配置：%s' % error
    try:
        from safetensors import safe_open
        with safe_open(os.path.join(model_dir, 'model.safetensors'), framework='np') as handle:
            keys = set(handle.keys())
        layers = int(cfg.get('num_hidden_layers') or 0)
        needed = {
            'embeddings.word_embeddings.weight',
            'embeddings.position_embeddings.weight',
            'embeddings.token_type_embeddings.weight',
            'embeddings.LayerNorm.weight',
            'embeddings.LayerNorm.bias',
        }
        for index in range(max(1, layers)):
            prefix = 'encoder.layer.%d.' % index
            for name in (
                'attention.self.query.weight', 'attention.self.query.bias',
                'attention.self.key.weight', 'attention.self.key.bias',
                'attention.self.value.weight', 'attention.self.value.bias',
                'attention.output.dense.weight', 'attention.output.dense.bias',
                'attention.output.LayerNorm.weight', 'attention.output.LayerNorm.bias',
                'intermediate.dense.weight', 'intermediate.dense.bias',
                'output.dense.weight', 'output.dense.bias',
                'output.LayerNorm.weight', 'output.LayerNorm.bias',
            ):
                needed.add(prefix + name)
        missing = sorted(needed - keys)
        if missing:
            return False, '权重缺 %d 个张量：%s' % (len(missing), ', '.join(missing[:3]))
    except Exception as error:  # noqa: BLE001
        return False, '检查 safetensors 失败：%s' % error
    return True, ''


class NumpyBertEmbedder:
    """手写 BERT 前向：省掉 torch/transformers 两个重包，用速度换内存和启动。"""

    backend = 'numpy'

    def __init__(self, model_dir, threads, max_length):
        import numpy as np
        from tokenizers import Tokenizer
        from safetensors.numpy import load_file

        # 这些变量必须在 import numpy 之前设好，OpenBLAS/MKL 才认。
        for name in ('OPENBLAS_NUM_THREADS', 'OMP_NUM_THREADS', 'MKL_NUM_THREADS'):
            os.environ.setdefault(name, str(max(1, int(threads))))

        with open(os.path.join(model_dir, 'config.json'), 'r', encoding='utf-8') as handle:
            cfg = json.load(handle)
        self._np = np
        self.hidden = int(cfg['hidden_size'])
        self.heads = int(cfg['num_attention_heads'])
        self.head_dim = self.hidden // self.heads
        self.layers = int(cfg['num_hidden_layers'])
        self.eps = float(cfg.get('layer_norm_eps') or 1e-12)
        self.max_length = max(16, int(max_length))
        self.dim = self.hidden
        self._lock = threading.Lock()

        self.tokenizer = Tokenizer.from_file(os.path.join(model_dir, 'tokenizer.json'))
        self.tokenizer.enable_truncation(max_length=self.max_length)
        weights = load_file(os.path.join(model_dir, 'model.safetensors'))
        # pooler 用不上，早点丢掉，省几 MB。
        for key in [key for key in weights if key.startswith('pooler.')]:
            weights.pop(key, None)
        self.weights = weights
        self.embedding = {
            'word': weights['embeddings.word_embeddings.weight'],
            'position': weights['embeddings.position_embeddings.weight'],
            'token_type': weights['embeddings.token_type_embeddings.weight'],
            'ln_w': weights['embeddings.LayerNorm.weight'],
            'ln_b': weights['embeddings.LayerNorm.bias'],
        }
        self.blocks = []
        for index in range(self.layers):
            prefix = 'encoder.layer.%d.' % index
            self.blocks.append({
                'q_w': weights[prefix + 'attention.self.query.weight'],
                'q_b': weights[prefix + 'attention.self.query.bias'],
                'k_w': weights[prefix + 'attention.self.key.weight'],
                'k_b': weights[prefix + 'attention.self.key.bias'],
                'v_w': weights[prefix + 'attention.self.value.weight'],
                'v_b': weights[prefix + 'attention.self.value.bias'],
                'o_w': weights[prefix + 'attention.output.dense.weight'],
                'o_b': weights[prefix + 'attention.output.dense.bias'],
                'o_ln_w': weights[prefix + 'attention.output.LayerNorm.weight'],
                'o_ln_b': weights[prefix + 'attention.output.LayerNorm.bias'],
                'i_w': weights[prefix + 'intermediate.dense.weight'],
                'i_b': weights[prefix + 'intermediate.dense.bias'],
                'out_w': weights[prefix + 'output.dense.weight'],
                'out_b': weights[prefix + 'output.dense.bias'],
                'out_ln_w': weights[prefix + 'output.LayerNorm.weight'],
                'out_ln_b': weights[prefix + 'output.LayerNorm.bias'],
            })

    @staticmethod
    def _erf(x):
        # Abramowitz-Stegun 7.1.26，最大误差 1.5e-7；torch 的 gelu 用 erf，这里对齐。
        import numpy as np
        sign = np.sign(x)
        ax = np.abs(x)
        t = 1.0 / (1.0 + 0.3275911 * ax)
        y = 1.0 - (((((1.061405429 * t - 1.453152027) * t) + 1.421413741) * t - 0.284496736) * t + 0.254829592) * t * np.exp(-ax * ax)
        return sign * y

    def _gelu(self, x):
        import numpy as np
        return 0.5 * x * (1.0 + self._erf(x / np.sqrt(2.0)))

    def _layer_norm(self, x, weight, bias):
        mean = x.mean(-1, keepdims=True)
        var = x.var(-1, keepdims=True)
        return (x - mean) / self._np.sqrt(var + self.eps) * weight + bias

    def _forward(self, ids):
        np = self._np
        seq = len(ids)
        emb = self.embedding
        x = emb['word'][ids] + emb['position'][:seq] + emb['token_type'][0]
        x = self._layer_norm(x, emb['ln_w'], emb['ln_b'])
        for block in self.blocks:
            q = x @ block['q_w'].T + block['q_b']
            k = x @ block['k_w'].T + block['k_b']
            v = x @ block['v_w'].T + block['v_b']
            q = q.reshape(seq, self.heads, self.head_dim).transpose(1, 0, 2)
            k = k.reshape(seq, self.heads, self.head_dim).transpose(1, 0, 2)
            v = v.reshape(seq, self.heads, self.head_dim).transpose(1, 0, 2)
            scores = q @ k.transpose(0, 2, 1) / np.sqrt(self.head_dim)
            scores = scores - scores.max(-1, keepdims=True)
            probs = np.exp(scores)
            probs = probs / probs.sum(-1, keepdims=True)
            context = (probs @ v).transpose(1, 0, 2).reshape(seq, self.hidden)
            context = context @ block['o_w'].T + block['o_b']
            x = self._layer_norm(x + context, block['o_ln_w'], block['o_ln_b'])
            middle = self._gelu(x @ block['i_w'].T + block['i_b'])
            out = middle @ block['out_w'].T + block['out_b']
            x = self._layer_norm(x + out, block['out_ln_w'], block['out_ln_b'])
        cls = x[0]
        norm = float(np.linalg.norm(cls))
        return (cls / (norm + 1e-12)).astype(np.float32).tolist()

    def embed(self, texts):
        vectors = []
        with self._lock:
            for text in texts:
                ids = self.tokenizer.encode(text).ids
                vectors.append(self._forward(ids))
        return vectors


class State:
    def __init__(self):
        self.last_activity = time.time()
        self.started = time.time()
        self.stopping = False

    def touch(self):
        self.last_activity = time.time()


def make_handler(embedder, state, model_name):
    class Handler(BaseHTTPRequestHandler):
        protocol_version = 'HTTP/1.1'

        def log_message(self, fmt, *args):  # 安静：错误走 stderr 就够了
            return

        def _send(self, status, payload):
            body = json.dumps(payload, ensure_ascii=False).encode('utf-8')
            self.send_response(status)
            self.send_header('content-type', 'application/json; charset=utf-8')
            self.send_header('content-length', str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self):
            if self.path in ('/health', '/v1/health'):
                state.touch()
                self._send(200, {'ok': True, 'model': model_name, 'dim': embedder.dim, 'backend': embedder.backend})
                return
            self._send(404, {'error': 'not found'})

        def do_POST(self):
            if self.path not in ('/v1/embeddings', '/embeddings'):
                self._send(404, {'error': 'not found'})
                return
            try:
                length = int(self.headers.get('content-length') or '0')
            except ValueError:
                self._send(400, {'error': 'bad content-length'})
                return
            if length <= 0 or length > MAX_BODY_BYTES:
                self._send(400, {'error': 'body too large or empty'})
                return
            try:
                payload = json.loads(self.rfile.read(length).decode('utf-8'))
            except Exception as error:  # noqa: BLE001
                self._send(400, {'error': 'bad json: %s' % error})
                return
            raw = payload.get('input')
            if isinstance(raw, str):
                texts = [raw]
            elif isinstance(raw, list) and all(isinstance(item, str) for item in raw):
                texts = raw
            else:
                self._send(400, {'error': 'input must be a string or an array of strings'})
                return
            if len(texts) == 0:
                self._send(400, {'error': 'input is empty'})
                return
            state.touch()
            try:
                started = time.time()
                vectors = embedder.embed(texts)
            except Exception as error:  # noqa: BLE001
                log('embed failed: %s' % error)
                self._send(500, {'error': 'embed failed: %s' % error})
                return
            state.touch()
            self._send(200, {
                'object': 'list',
                'data': [
                    {'object': 'embedding', 'index': index, 'embedding': vector}
                    for index, vector in enumerate(vectors)
                ],
                'model': model_name,
                'backend': embedder.backend,
                'usage': {'prompt_tokens': 0, 'total_tokens': 0},
                'elapsed_ms': int((time.time() - started) * 1000),
            })

    return Handler


def idle_watcher(state, idle_seconds):
    while not state.stopping:
        time.sleep(1.0)
        if idle_seconds > 0 and time.time() - state.last_activity > idle_seconds:
            log('idle for %ss, exiting' % idle_seconds)
            sys.stdout.flush()
            os._exit(0)


def build_embedder(args):
    # 必须在 import numpy 之前设：OpenBLAS/MKL 只在初始化时读这些变量。
    for name in ('OPENBLAS_NUM_THREADS', 'OMP_NUM_THREADS', 'MKL_NUM_THREADS'):
        os.environ.setdefault(name, str(max(1, int(args.threads))))
    wanted = args.backend
    if wanted in ('auto', 'numpy'):
        ok, reason = _numpy_compatible(args.model)
        if ok:
            try:
                embedder = NumpyBertEmbedder(args.model, args.threads, args.max_length)
                log('numpy backend: hand-written BERT forward, no torch/transformers')
                return embedder
            except Exception as error:  # noqa: BLE001
                if wanted == 'numpy':
                    raise
                log('numpy backend failed (%s); falling back to torch' % error)
        elif wanted == 'numpy':
            raise SystemExit('numpy 后端不可用：%s' % reason)
        else:
            log('numpy backend not applicable (%s); using torch' % reason)
    return TorchEmbedder(args.model, args.threads, args.max_length, args.batch_size)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--model', required=True)
    parser.add_argument('--host', default='127.0.0.1')
    parser.add_argument('--port', type=int, default=0)
    parser.add_argument('--idle', type=int, default=120)
    parser.add_argument('--threads', type=int, default=2)
    parser.add_argument('--max-length', type=int, default=256)
    parser.add_argument('--batch-size', type=int, default=8)
    parser.add_argument('--backend', default='auto', choices=['auto', 'numpy', 'torch'])
    parser.add_argument('--name', default='bge-small-zh-v1.5')
    args = parser.parse_args()

    log('loading model from %s (backend=%s, threads=%s, max_length=%s)' % (args.model, args.backend, args.threads, args.max_length))
    started = time.time()
    embedder = build_embedder(args)
    log('model loaded in %.1fs, backend=%s, dim=%s' % (time.time() - started, embedder.backend, embedder.dim))

    state = State()
    threading.Thread(target=idle_watcher, args=(state, args.idle), daemon=True).start()
    server = ThreadingHTTPServer((args.host, args.port), make_handler(embedder, state, args.name))
    port = server.server_address[1]
    sys.stdout.write(READY_PREFIX + json.dumps({
        'port': port,
        # 真正吃内存的是这个进程。Windows 上父进程可能是 py.exe 启动器，
        # 插件要用这里的 pid 采 RSS / 杀进程，不能用 spawn 返回的 pid。
        'pid': os.getpid(),
        'dim': embedder.dim,
        'model': args.name,
        'backend': embedder.backend,
        'maxLength': args.max_length,
    }) + '\n')
    sys.stdout.flush()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        state.stopping = True
        server.shutdown()


if __name__ == '__main__':
    main()
