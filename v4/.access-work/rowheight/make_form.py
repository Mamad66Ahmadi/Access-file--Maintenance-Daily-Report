import re, sys

SPACE = '    '

class Node:
    def __init__(self, kind):
        self.kind = kind      # 'Form', 'Section', 'FormHeader', 'Label', 'TextBox', ...
        self.props = []       # list of [key, value] where value is str or list[str] (block)
        self.children = []
        self.is_group = False # anonymous layout group

    def get(self, key):
        for p in self.props:
            if p[0] == key:
                return p[1]
        return None

    def set(self, key, value):
        for p in self.props:
            if p[0] == key:
                p[1] = value
                return
        self.props.append([key, value])

    def drop(self, key):
        self.props = [p for p in self.props if p[0] != key]

BLOCK_OPEN = re.compile(r'^([A-Za-z][A-Za-z0-9_]*)\s*=\s*Begin$')

def parse(lines):
    stack = []
    roots = []
    block_indent = None
    block_close = None
    pending = None

    def attach(node):
        if stack:
            stack[-1].children.append(node)
        else:
            roots.append(node)

    for raw in lines:
        if block_close is not None:
            if raw.rstrip() == block_close:
                block_close = None
            else:
                pending[1].append(raw)
            continue

        s = raw.strip()
        if not s:
            continue
        if s == 'Begin' or s.startswith('Begin '):
            node = Node('' if s == 'Begin' else s[len('Begin '):].strip())
            node.is_group = s == 'Begin'
            attach(node)
            stack.append(node)
            continue
        if s == 'End':
            if not stack:
                raise ValueError('unbalanced End: %r' % raw)
            stack.pop()
            continue
        m = BLOCK_OPEN.match(s)
        if m:
            indent = len(raw) - len(raw.lstrip(' '))
            pending = [m.group(1), []]
            stack[-1].props.append(pending)
            block_close = ' ' * indent + 'End'
            continue
        m = re.match(r'^([A-Za-z][A-Za-z0-9_]*)\s*=(.*)$', s)
        if not m:
            raise ValueError('unparsed line: %r' % raw)
        stack[-1].props.append([m.group(1), m.group(2).strip()])

    if stack:
        raise ValueError('unclosed blocks: %r' % [n.kind for n in stack])
    return roots

def emit(nodes, out, indent=0):
    for node in nodes:
        pad = ' ' * indent
        out.append(pad + ('Begin' if node.is_group else 'Begin ' + node.kind))
        for key, value in node.props:
            assert isinstance(key, str), node.kind
            if isinstance(value, list):
                out.append(pad + '    ' + key + ' = Begin')
                out.extend(value)
                out.append(pad + '    End')
            else:
                out.append(pad + '    ' + key + ' =' + value)
        emit(node.children, out, indent + 4)
        out.append(pad + 'End')

def find(root, kind):
    for child in root.children:
        if child.kind == kind:
            return child
    return None

def label_block(name):
    return 'Label' if name.startswith('Label') else None

def main(src, dst):
    with open(src, 'rb') as fh:
        data = fh.read()
    bom = data.startswith(b'\xff\xfe')
    text = data.decode('utf-16-le')
    if bom:
        text = text[1:]
    lines = text.split('\r\n')
    cut = lines.index('CodeBehindForm')
    code_lines = lines[cut:]
    lines = lines[:cut]
    head_at = lines.index('Begin Form')
    preamble = lines[:head_at]
    roots = parse(lines[head_at:])
    root = roots[0]
    assert root.kind == 'Form', root.kind
    out = []
    emit(roots, out)
    print('round-trip identical:', preamble + out == lines)
    print('code lines:', len(code_lines))

if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
