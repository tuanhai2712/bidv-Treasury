# ── Stage 1: Build ──────────────────────────────────────────────────────────
FROM eclipse-temurin:17-jdk-alpine AS build
WORKDIR /app

# Copy Maven wrapper + pom trước để cache layer dependency
COPY .mvn/ .mvn/
COPY mvnw pom.xml ./
RUN ./mvnw dependency:go-offline -q

# Copy source và build
COPY src ./src
RUN ./mvnw clean package -DskipTests -q

# ── Stage 2: Run ─────────────────────────────────────────────────────────────
FROM eclipse-temurin:17-jre-alpine
WORKDIR /app

# Tạo user non-root để tăng bảo mật
RUN addgroup -S spring && adduser -S spring -G spring
USER spring

COPY --from=build /app/target/*.jar app.jar

# Render / Railway inject PORT qua biến môi trường
EXPOSE 8080

# -Xmx384m: giới hạn heap để fit trong 512 MB free tier của Render
ENTRYPOINT ["java", "-Xmx384m", "-jar", "app.jar"]
