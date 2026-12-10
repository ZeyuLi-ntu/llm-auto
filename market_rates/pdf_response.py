"""Reject bank access pages disguised as successful PDF downloads."""


def checked_pdf(response, label='PDF'):
    if response.status != 200:
        raise ValueError(f'{label} HTTP {response.status}')
    data = response.body()
    if not data.startswith(b'%PDF'):
        kind = response.headers.get('content-type', 'unknown')
        raise ValueError(f'{label} 附件不是PDF（HTTP {response.status}, Content-Type {kind}）')
    return data
