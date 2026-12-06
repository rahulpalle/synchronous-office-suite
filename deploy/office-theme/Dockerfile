ARG OFFICE_IMAGE=collabora/code:26.04.6.2.1@sha256:a2f5d4e88addd46033d8440f7a13b82f7e6fe444bf8c6b5a3eadc789f0b5342b
FROM ${OFFICE_IMAGE} AS office
FROM node:24-bookworm-slim@sha256:f3690d9da7fcdea20facb2f14f08cbd0f6e442164d8b4bae44f11e850597b48f AS theme
WORKDIR /theme
COPY --from=office /usr/share/coolwsd/browser/dist/bundle.js original.js
COPY --from=office /usr/share/coolwsd/browser/dist/bundle.css bundle.css
COPY --from=office /usr/share/coolwsd/browser/dist/welcome/welcome.css original-welcome.css
COPY deploy/office-theme/outline.mjs deploy/office-theme/pencil.js deploy/office-theme/scout-selection.js deploy/office-theme/workspace.css deploy/office-theme/welcome.css ./
RUN node outline.mjs original.js bundle.js && cat pencil.js scout-selection.js >> bundle.js && cat workspace.css >> bundle.css && cat welcome.css >> original-welcome.css

FROM office
COPY --from=theme /theme/bundle.js /usr/share/coolwsd/browser/dist/bundle.js
COPY --from=theme /theme/bundle.css /usr/share/coolwsd/browser/dist/bundle.css
COPY --from=theme /theme/original-welcome.css /usr/share/coolwsd/browser/dist/welcome/welcome.css
COPY deploy/office-theme/writer-page.xcd /opt/collaboraoffice/share/registry/writer-page.xcd
COPY vendor/fonts/instrument-sans.ttf vendor/fonts/OFL.txt /usr/share/coolwsd/browser/dist/workspace-fonts/
