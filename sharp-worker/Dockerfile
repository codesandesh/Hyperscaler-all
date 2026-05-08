FROM node:20-alpine

RUN apk add --no-cache \
      vips-dev \
      librsvg \
      fontconfig \
      ttf-liberation \
      font-noto \
      font-noto-extra \
      build-base \
      python3

WORKDIR /app

COPY package.json .
RUN npm install --omit=dev

COPY server.js .

EXPOSE 3000

CMD ["node", "server.js"]
