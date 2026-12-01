Feature: HH.kz Login System

  Scenario: Successful login with correct credentials
    Given the API is running
    When I send login request
    Then the response status code should be 200
    And the response should contain a token
