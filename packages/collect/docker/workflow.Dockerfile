ARG BASE_IMAGE=pptxbench-collector:local
FROM ${BASE_IMAGE}

USER root
COPY artifacts/pptxdk.tgz ./
RUN --mount=type=cache,target=/root/.npm \
    npm pkg set 'dependencies.@officedk/pptxdk=file:pptxdk.tgz' \
      'dependencies.fflate=0.8.3' 'dependencies.@xmldom/xmldom=0.9.12' \
    && npm install --omit=dev --no-audit --no-fund --prefer-offline
COPY collect/ ./collect/
ENV PATH=/opt/pptxbench/node_modules/.bin:$PATH
USER node
