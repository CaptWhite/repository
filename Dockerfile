FROM node:22-alpine AS build

WORKDIR /app

COPY package*.json ./
RUN npm ci

COPY . .

# Vite necesita conocer las variables VITE_* durante la compilación.
ARG VITE_MS_CLIENT_ID
ARG VITE_REDIRECT_URI=http://localhost:9090/auth/redirect
ENV VITE_MS_CLIENT_ID=$VITE_MS_CLIENT_ID
ENV VITE_REDIRECT_URI=$VITE_REDIRECT_URI
RUN npm run build

FROM nginx:1.29-alpine AS runtime

COPY nginx.conf /etc/nginx/conf.d/default.conf
COPY --from=build /app/dist /usr/share/nginx/html

EXPOSE 80

CMD ["nginx", "-g", "daemon off;"]
