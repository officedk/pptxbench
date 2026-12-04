ARG BASE_IMAGE=pptxbench-collector:local
FROM ${BASE_IMAGE}

USER root
COPY artifacts/ ./
# A supplied lock reproduces the exact dependency closure of an earlier collection.
RUN --mount=type=cache,target=/root/.npm \
    npm pkg set 'dependencies.@officedk/pptxdk=file:pptxdk.tgz' \
      'dependencies.@pptxdk/validation=file:validation.tgz' \
      'dependencies.fflate=0.8.3' 'dependencies.@xmldom/xmldom=0.9.12' \
    && if test -f runtime-lock.json; then \
      cp runtime-lock.json package-lock.json; \
      npm ci --omit=dev --no-audit --no-fund --prefer-offline; \
    else \
      npm install --omit=dev --no-audit --no-fund --prefer-offline; \
    fi
COPY collect/ ./collect/
ENV PATH=/opt/pptxbench/node_modules/.bin:$PATH
USER node
