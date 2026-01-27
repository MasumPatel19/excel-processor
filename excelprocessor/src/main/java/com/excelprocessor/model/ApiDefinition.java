package com.excelprocessor.model;

import org.springframework.http.HttpMethod;

import java.util.Map;
import java.util.function.Function;

public class ApiDefinition {
    private final String name;
    private final String endpoint;
    private final HttpMethod method;
    // private final boolean hasRequestBody;
    private final Function<Map<String, Object>, Object> requestBodyBuilder;
    private final Function<Map<String, Object>, Map<String, String>> pathParamsBuilder;
    private final ServiceType serviceType;

    public enum ServiceType {
        PLUTO,
        CAMPAIGN,
        MONITORING;
    }


    public ApiDefinition(String name,
                         String endpoint,
                         HttpMethod method,
                         //  boolean hasRequestBody,
                         Function<Map<String, Object>, Object> requestBodyBuilder,
                         Function<Map<String, Object>, Map<String, String>> pathParamsBuilder,
                         ServiceType serviceType) {
        this.name = name;
        this.endpoint = endpoint;
        this.method = method;
        // this.hasRequestBody = hasRequestBody;
        this.requestBodyBuilder = requestBodyBuilder;
        this.pathParamsBuilder = pathParamsBuilder;
        this.serviceType = serviceType;
    }

    public String getName() {
        return name;
    }

    public String getEndpoint() {
        return endpoint;
    }

    public HttpMethod getMethod() {
        return method;
    }

    // public boolean isHasRequestBody() {
    //     return hasRequestBody;
    // }

    public Function<Map<String, Object>, Object> getRequestBodyBuilder() {
        return requestBodyBuilder;
    }
    public Function<Map<String, Object>, Map<String, String>> getPathParamsBuilder() {
        return pathParamsBuilder;
    }
    public ServiceType getServiceType() {
        return serviceType;
    }
}
