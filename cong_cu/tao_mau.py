import sys
from sst.mau_nhap import tao

if __name__ == "__main__":
    tao(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
