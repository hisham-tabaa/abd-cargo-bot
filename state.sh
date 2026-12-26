#!/bin/bash
# data/ is private: only its encrypted form (state.enc) is stored in the repository.
set -euo pipefail
sum() { find data -type f -print0 2>/dev/null | sort -z | xargs -0 -r sha256sum | sha256sum; }
case "$1" in
  open)
    mkdir -p data
    if [ -f state.enc ]; then openssl enc -d -aes-256-cbc -pbkdf2 -iter 200000 -pass env:DATA_KEY -in state.enc | tar xz; fi
    sum > .state.sum ;;
  close)
    if [ "$(sum)" = "$(cat .state.sum)" ]; then exit 0; fi
    tar cz data | openssl enc -aes-256-cbc -pbkdf2 -iter 200000 -salt -pass env:DATA_KEY -out state.enc ;;
esac
