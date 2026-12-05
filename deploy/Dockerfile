FROM node:24-bookworm-slim@sha256:f3690d9da7fcdea20facb2f14f08cbd0f6e442164d8b4bae44f11e850597b48f
WORKDIR /srv/synchronous
COPY *.js *.mjs *.html *.css ./
COPY vendor ./vendor
COPY beta ./beta
RUN mkdir -p /data && chown node:node /data
USER node
ENV NODE_ENV=production SYNCHRONOUS_DATA_DIR=/data SYNCHRONOUS_BIND=0.0.0.0 PORT=8090
EXPOSE 8090
CMD ["node", "beta/server.mjs"]
